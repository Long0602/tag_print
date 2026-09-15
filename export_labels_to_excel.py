
"""
把 preview.html（hiprint 打印预览页面）中的所有标签导出到一个 Excel 表格中。

原理：
  1. 解析 preview.html，切分出每个标签（hiprint-printPaper），
     提取其中的文本元素（位置/字体/大小/加粗）和条形码（Data Matrix 二维码 SVG）。
  2. 用 PIL 把二维码 SVG 的黑色模块画成 PNG 图片。
  3. 用 xlsxwriter 生成 Excel：
     - 每个标签占 2 列 x 12 行的区域（物理尺寸 90mm x 60mm，与标签纸一致）；
     - 文本用无边框文本框按原坐标精确定位，二维码用图片按原坐标定位，
       样式（微软雅黑 / 10.5pt / 加粗）与页面中保持一致；
     - 按 A4 纵向排版分页，每页 1 列 x 4 行 = 4 个标签，可直接打印后裁切。

用法：
    python3 export_labels_to_excel.py [输入html]
    - 不带参数：弹窗选择 preview.html，输出到同目录的 备货标签打印表.xlsx
    - 打包成 exe 后：双击运行选文件，或直接把 html 文件拖到 exe 图标上

依赖：
    pip install xlsxwriter pillow
"""
import re
import html
import os
import sys
import shutil
import subprocess
import tempfile

import xlsxwriter
from PIL import Image

# ---------------- 可配置参数 ----------------
TAGS_PER_ROW = 1        # 每行放几个标签（标签宽 90mm，A4 纵向单列排版）
ROWS_PER_PAGE = 4       # 每页放几行标签（标签高 60mm，A4 纵向每页最多 4 行）
# 标签块网格：2 列 x 12 行，物理尺寸 90mm x 60mm
COLS_PER_TAG = 2
ROWS_PER_TAG = 12
COL_WIDTH_PX = 170      # 每列 45mm ≈ 170px（96dpi）
ROW_HEIGHT_PX = 19      # 每行 60mm/12 ≈ 18.9px

# 字段位置微调：{字段前缀: (左移pt, 下移pt)}，负值表示反向移动
ADJUST = {
    '有效期': (20, 10),   # 有效期字段：左移 20pt、下移 10pt
}
# -------------------------------------------

PT2PX = 96.0 / 72.0     # 1pt = 1.3333px（96dpi）

STYLE_RE = re.compile(r'([a-z-]+)\s*:\s*([^;]+)', re.I)
TEXT_EL_RE = re.compile(
    r'<div tabindex="1" class="hiprint-printElement hiprint-printElement-text" '
    r'style="([^"]*)"><div class="hiprint-printElement-text-content '
    r'hiprint-printElement-content" style="([^"]*)">(.*?)</div></div>', re.S)
USE_RE = re.compile(r'<use x="(\d+)" y="(\d+)"')
SVG_SIZE_RE = re.compile(r'viewBox="0 0 (\d+) (\d+)"')
TITLE_RE = re.compile(r'title="([^"]*)"')


def parse_style(style):
    """把 'left: 90pt; top: 3pt; ...' 解析成字典，数值属性转 float。"""
    style = html.unescape(style)
    d = {}
    for m in STYLE_RE.finditer(style):
        k, v = m.group(1).strip(), m.group(2).strip()
        try:
            d[k] = float(re.sub(r'[a-z%]+$', '', v).strip())
        except ValueError:
            d[k] = v
    return d


def clean_text(s):
    s = re.sub(r'<br\s*/?>', '\n', s)
    s = re.sub(r'<[^>]+>', '', s)
    s = html.unescape(s)
    return s.replace('\xa0', ' ')


def parse_label(seg):
    """从一段 printPaper HTML 中解析出一个标签的元素列表。"""
    label = {'barcode': None, 'texts': []}
    for m in TEXT_EL_RE.finditer(seg):
        style = parse_style(m.group(1))
        content = m.group(3)
        if 'title="H0|' in content or '<svg' in content:
            # 条形码（二维码）元素
            tm = TITLE_RE.search(content)
            sm = SVG_SIZE_RE.search(content)
            uses = [(int(x), int(y)) for x, y in USE_RE.findall(content)]
            label['barcode'] = {
                'left': style.get('left', 0),
                'top': style.get('top', 0),
                'width': style.get('width', 72),
                'height': style.get('height', 72),
                'size': int(sm.group(1)) if sm else 37,
                'uses': uses,
                'title': tm.group(1) if tm else '',
            }
        else:
            cs = parse_style(m.group(2))
            text = clean_text(content)
            if not text.strip():
                continue
            label['texts'].append({
                'left': style.get('left', 0),
                'top': style.get('top', 0),
                'width': style.get('width', 100),
                'height': style.get('height', 10),
                'font': style.get('font-family', 'Microsoft YaHei').strip('"'),
                'size': style.get('font-size', 10.5),
                'bold': str(style.get('font-weight', '')).lower() in ('bold', 'bolder', '700', '800', '900'),
                'align': 'center' if 'center' in cs.get('text-align', '') else 'left',
                'text': text,
            })
    return label


def make_barcode_png(label, out_path):
    """把二维码的黑色模块画成 PNG（整数倍最近邻放大，保证打印扫描清晰）。"""
    b = label['barcode']
    n = b['size']
    img = Image.new('1', (n, n), 1)  # 白色底
    for x, y in b['uses']:
        if 0 <= x < n and 0 <= y < n:
            img.putpixel((x, y), 0)
    # 放大到 n 的 3 倍（整数倍，边缘锐利），Excel 中再缩放到原标签尺寸
    img = img.resize((n * 3, n * 3), Image.NEAREST)
    img.save(out_path)


def build_excel(labels, out_path, barcode_dir):
    wb = xlsxwriter.Workbook(out_path)
    ws = wb.add_worksheet('备货标签')

    # ---- 页面设置：A4 纵向，窄边距，100% 缩放 ----
    ws.set_paper(9)                    # A4（默认纵向）
    ws.set_margins(left=0.2, right=0.2, top=0.2, bottom=0.2)   # 约 5mm
    ws.set_print_scale(100)
    ws.hide_gridlines(2)

    # ---- 列宽 / 行高：按标签物理尺寸设置 ----
    n_cols = COLS_PER_TAG * TAGS_PER_ROW
    for c in range(n_cols):
        ws.set_column_pixels(c, c, COL_WIDTH_PX)

    n_row_blocks = (len(labels) + TAGS_PER_ROW - 1) // TAGS_PER_ROW
    for r in range(n_row_blocks * ROWS_PER_TAG):
        ws.set_row_pixels(r, ROW_HEIGHT_PX)

    # ---- 逐个标签放置元素 ----
    none_line = {'none': True}
    none_fill = {'none': True}

    for idx, label in enumerate(labels):
        r0 = (idx // TAGS_PER_ROW) * ROWS_PER_TAG   # 标签块左上角行
        c0 = (idx % TAGS_PER_ROW) * COLS_PER_TAG    # 标签块左上角列

        # 条形码图片（111px = 37x3 整数倍放大，缩放回原标签 72pt 物理尺寸）
        b = label['barcode']
        if b:
            png = os.path.join(barcode_dir, 'barcode_%03d.png' % idx)
            scale = b['width'] * PT2PX / (b['size'] * 3)
            ws.insert_image(r0, c0, png, {
                'x_offset': int(round(b['left'] * PT2PX)),
                'y_offset': int(round(b['top'] * PT2PX)),
                'x_scale': scale,
                'y_scale': scale,
            })

        # 文本元素（支持按字段前缀微调位置）
        for t in label['texts']:
            left, top = t['left'], t['top']
            for prefix, (dx, dy) in ADJUST.items():
                if t['text'].startswith(prefix):
                    left -= dx
                    top += dy
                    break
            ws.insert_textbox(r0, c0, t['text'], {
                'width': int(round(t['width'] * PT2PX)),
                'height': int(round(t['height'] * PT2PX)),
                'x_offset': int(round(left * PT2PX)),
                'y_offset': int(round(top * PT2PX)),
                'font': {'name': t['font'], 'size': t['size'], 'bold': t['bold']},
                'align': {'horizontal': t['align'], 'vertical': 'middle'},
                'line': none_line,
                'fill': none_fill,
                'text_wrap': False,
            })

    # ---- 打印区域 + 分页符：每页 TAGS_PER_ROW x ROWS_PER_PAGE 个标签 ----
    ws.print_area(0, 0, n_row_blocks * ROWS_PER_TAG - 1, n_cols - 1)

    v_breaks = [c * COLS_PER_TAG * TAGS_PER_ROW
                for c in range(1, (n_cols // (COLS_PER_TAG * TAGS_PER_ROW)) + 1)]
    h_breaks = [r * ROWS_PER_TAG * ROWS_PER_PAGE
                for r in range(1, (n_row_blocks // ROWS_PER_PAGE) + 1)]
    # 只有超过一页才需要分页符
    if v_breaks and v_breaks[-1] < n_cols:
        ws.set_v_pagebreaks(v_breaks)
    if h_breaks and h_breaks[-1] < n_row_blocks * ROWS_PER_TAG:
        ws.set_h_pagebreaks(h_breaks)

    wb.close()


def parse_file(src):
    """解析 html 文件，返回标签列表。"""
    with open(src, encoding='utf-8') as f:
        content = f.read()

    # 按 printPaper 切分每个标签
    starts = [m.start() for m in re.finditer(r'<div class="hiprint-printPaper"', content)]
    starts.append(len(content))
    labels = []
    for i in range(len(starts) - 1):
        seg = content[starts[i]:starts[i + 1]]
        lab = parse_label(seg)
        if lab['texts'] or lab['barcode']:
            labels.append(lab)
    return labels


def get_unique_codes(labels):
    """提取每个标签的唯一码（“唯 一 码”字段的数字部分）。"""
    codes = []
    for lab in labels:
        code = ''
        for t in lab['texts']:
            if '唯一码' in t['text'].replace(' ', '') or '唯' in t['text'] and '码' in t['text']:
                code = re.sub(r'[^0-9]', '', t['text'])
                break
        codes.append(code)
    return codes


def process(src, dst, copies=1):
    """解析 html 并生成 xlsx，返回标签数量。

    copies: 每个标签打印份数，同一唯一码连续重复（001,001,002,002...）。
    """
    labels = parse_file(src)
    if not labels:
        raise ValueError('文件中没有找到标签数据')

    # 同一唯一码打印多份：每个标签按份数连续重复
    copies = max(1, int(copies))
    labels = [lab for lab in labels for _ in range(copies)]

    # 二维码 PNG 放临时目录，用完清理
    barcode_dir = tempfile.mkdtemp(prefix='label_bc_')
    try:
        for idx, lab in enumerate(labels):
            if lab['barcode']:
                make_barcode_png(lab, os.path.join(barcode_dir, 'barcode_%03d.png' % idx))
        build_excel(labels, dst, barcode_dir)
    finally:
        shutil.rmtree(barcode_dir, ignore_errors=True)
    return len(labels)


def mac_pick_input():
    """macOS：用系统原生文件选择对话框（不依赖 Tk）。"""
    script = ('POSIX path of (choose file with prompt '
              '"请选择标签预览页面（preview.html）")')
    try:
        r = subprocess.run(['osascript', '-e', script],
                           capture_output=True, text=True, timeout=300)
        path = r.stdout.strip()
        return path if path and os.path.isfile(path) else ''
    except Exception:
        return ''


def mac_notify(title, message):
    """macOS：用系统原生弹窗提示。"""
    try:
        msg = message.replace('\\', '\\\\').replace('"', '\\"')
        script = ('display dialog "%s" buttons {"好"} '
                  'default button 1 with title "%s" with icon note' % (msg, title))
        subprocess.run(['osascript', '-e', script],
                       capture_output=True, text=True, timeout=300)
    except Exception:
        pass


def mac_ask_open_dir(dst):
    """macOS：询问是否打开输出目录，是则用 Finder 打开。"""
    try:
        script = ('display dialog "已生成标签表格，是否打开所在文件夹？" '
                  'buttons {"取消", "打开"} default button 2 '
                  'with title "完成" with icon note')
        r = subprocess.run(['osascript', '-e', script],
                           capture_output=True, text=True, timeout=300)
        if '打开' in r.stdout:
            subprocess.Popen(['open', os.path.dirname(os.path.abspath(dst))])
    except Exception:
        pass


def gui_pick_input():
    """弹窗选择 preview.html（mac 用系统对话框，其他平台用 tkinter）。"""
    if sys.platform == 'darwin':
        return mac_pick_input()
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        path = filedialog.askopenfilename(
            title='请选择标签预览页面（preview.html）',
            filetypes=[('HTML 文件', '*.html'), ('所有文件', '*.*')])
        root.destroy()
        return path or ''
    except Exception:
        return ''


def gui_notify(title, message):
    """弹窗提示（mac 用系统对话框，其他平台用 tkinter，失败时静默）。"""
    if sys.platform == 'darwin':
        mac_notify(title, message)
        return
    try:
        import tkinter as tk
        from tkinter import messagebox
        root = tk.Tk()
        root.withdraw()
        messagebox.showinfo(title, message)
        root.destroy()
    except Exception:
        pass


def gui_ask_open_dir(dst):
    """询问是否打开输出目录。"""
    if sys.platform == 'darwin':
        mac_ask_open_dir(dst)
        return
    try:
        import tkinter as tk
        from tkinter import messagebox
        root = tk.Tk()
        root.withdraw()
        if messagebox.askyesno('完成', '已生成标签表格。\n是否打开所在文件夹？'):
            d = os.path.dirname(os.path.abspath(dst))
            if sys.platform == 'win32':
                os.startfile(d)
            else:
                os.system('xdg-open "%s"' % d)
        root.destroy()
    except Exception:
        pass


def is_gui_mode():
    """判断是否 GUI 模式：双击/拖拽 exe（无控制台）时为 True。"""
    if sys.stdout is None:
        return True
    try:
        return not sys.stdout.isatty()   # app 打包时 stdout 指向 /dev/null
    except Exception:
        return False


def main():
    # 拖拽文件到 exe 或命令行传参：逐个处理；否则弹窗选择文件
    args = [a for a in sys.argv[1:] if os.path.isfile(a)]
    if not args:
        src = gui_pick_input()
        if not src:
            return
        args = [src]

    gui_mode = is_gui_mode() or len(sys.argv) <= 1

    for src in args:
        dst = os.path.join(os.path.dirname(os.path.abspath(src)), '备货标签打印表.xlsx')
        try:
            n = process(src, dst)
            msg = '共 %d 个标签，已生成：\n%s' % (n, dst)
            if gui_mode:
                gui_notify('完成', msg)
                gui_ask_open_dir(dst)
            else:
                print('共解析到 %d 个标签' % n)
                print('已生成: %s' % dst)
        except Exception as e:
            if gui_mode:
                gui_notify('出错', '%s\n%s' % (src, e))
            else:
                print('出错: %s' % e)


if __name__ == '__main__':
    main()
