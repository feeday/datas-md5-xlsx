# -*- coding: utf-8 -*-
"""Read-only dataset manifest generator (Windows GUI)."""
import os
import sys
import stat
import time
import hashlib
import queue
import threading
import tempfile
from pathlib import Path, PureWindowsPath
from collections import Counter
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import xlsxwriter
from extractor import ExtractDialog

HEADERS = ['提交相对路径', 'MD5', '字节数', '源数据完整路径']
MAX_ROWS = 1048575
BLOCK = 8 * 1024 * 1024

class Cancelled(Exception):
    pass

def check(event):
    if event.is_set():
        raise Cancelled('已取消，未生成正式提交表。')

def is_link(path):
    return path.is_symlink() or bool(getattr(path.lstat(), 'st_file_attributes', 0) & getattr(stat, 'FILE_ATTRIBUTE_REPARSE_POINT', 0x400))

def scan(root, event, notify):
    def fail(error):
        raise error
    items, total = [], 0
    for base, dirs, files in os.walk(root, onerror=fail, followlinks=False):
        check(event)
        dirs.sort(key=str.casefold)
        files.sort(key=str.casefold)
        for name in dirs:
            check(event)
            p = Path(base) / name
            if is_link(p):
                raise RuntimeError(f'发现链接目录，已停止：{p}')
        for name in files:
            check(event)
            p = Path(base) / name
            if is_link(p) or not p.is_file():
                raise RuntimeError(f'发现链接或非普通文件：{p}')
            st = p.stat()
            items.append((p, st.st_size, st.st_mtime_ns))
            total += st.st_size
            if len(items) % 1000 == 0:
                notify(('scan', len(items), total))
    if not items:
        raise ValueError('所选目录中没有文件。')
    return items, total

def generate(source, output, event, notify):
    root = Path(source).resolve(strict=True)
    out = Path(output).expanduser().resolve()
    if not root.is_dir():
        raise ValueError('请选择有效的数据目录。')
    if out.suffix.lower() != '.xlsx':
        raise ValueError('输出必须为 .xlsx 文件。')
    if root in out.parents:
        raise ValueError('Excel必须保存在数据目录之外，避免修改或重复扫描源数据。')
    if not out.parent.is_dir():
        raise ValueError('保存目录不存在。')
    if out.exists():
        raise FileExistsError('输出文件已存在，请更换名称，避免覆盖历史提交表。')
    items, total = scan(root, event, notify)
    notify(('start', len(items), total))
    fd, tmpname = tempfile.mkstemp(prefix='.manifest_', suffix='.xlsx', dir=out.parent)
    os.close(fd)
    tmp = Path(tmpname)
    counts = Counter()
    done = 0
    start = time.monotonic()
    last = 0.0
    try:
        opts = {'constant_memory': True, 'strings_to_formulas': False, 'strings_to_urls': False, 'tmpdir': str(out.parent)}
        with xlsxwriter.Workbook(str(tmp), opts) as wb:
            header = wb.add_format({'bold': True, 'font_color': '#FFFFFF', 'bg_color': '#24476B', 'valign': 'vcenter', 'font_name': 'Microsoft YaHei', 'font_size': 10})
            txt = wb.add_format({'font_name': 'Microsoft YaHei', 'font_size': 10, 'num_format': '@'})
            num = wb.add_format({'font_name': 'Microsoft YaHei', 'font_size': 10, 'num_format': '#,##0'})
            ws, row = None, 0
            def progress(i, p, n):
                nonlocal last
                now = time.monotonic()
                if now-last >= .2 or i == len(items):
                    notify(('progress', i, len(items), done+n, total, p.name, now-start))
                    last = now
            for i, (p, size, mtime) in enumerate(items, 1):
                check(event)
                st = p.stat()
                if (st.st_size, st.st_mtime_ns) != (size, mtime):
                    raise RuntimeError(f'扫描后文件发生变化：{p}')
                h, n = hashlib.md5(), 0
                with p.open('rb') as f:
                    while True:
                        check(event)
                        b = f.read(BLOCK)
                        if not b:
                            break
                        h.update(b)
                        n += len(b)
                        progress(i-1, p, n)
                st = p.stat()
                if n != size or (st.st_size, st.st_mtime_ns) != (size, mtime):
                    raise RuntimeError(f'计算MD5期间文件发生变化：{p}')
                if ws is None or row > MAX_ROWS:
                    if ws is not None:
                        ws.autofilter(0, 0, row-1, 3)
                    index = (i-1)//MAX_ROWS+1
                    ws = wb.add_worksheet('提交明细' if index == 1 else f'提交明细_{index}')
                    ws.freeze_panes(1, 0)
                    ws.set_row(0, 25)
                    ws.set_column(0, 0, 54, txt)
                    ws.set_column(1, 1, 36, txt)
                    ws.set_column(2, 2, 18, num)
                    ws.set_column(3, 3, 90, txt)
                    ws.write_row(0, 0, HEADERS, header)
                    row = 1
                md5 = h.hexdigest()
                for col, value in ((0, str(p.relative_to(root))), (1, md5), (3, str(p))):
                    if ws.write_string(row, col, value, txt) != 0:
                        raise RuntimeError(f'Excel文本字段过长或写入失败：{p}')
                ws.write_number(row, 2, size, num)
                row += 1
                done += n
                counts[(size, md5)] += 1
                progress(i, p, 0)
            ws.autofilter(0, 0, row-1, 3)
            check(event)
            notify(('saving',))
        check(event)
        if scan(root, event, lambda _: None) != (items, total):
            raise RuntimeError('扫描期间源目录发生变化，请暂停数据生产后重新生成。')
        check(event)
        if out.exists():
            raise FileExistsError('输出文件已存在，未覆盖。')
        # Windows rename fails if the target exists.
        tmp.rename(out)
        return {'path': str(out), 'files': len(items), 'bytes': total,
                'duplicates': sum(v-1 for v in counts.values()), 'seconds': time.monotonic()-start}
    finally:
        tmp.unlink(missing_ok=True)

def gib(n):
    return f'{n/1024**3:,.3f} GiB'

class App:
    def __init__(self, root):
        self.root = root
        root.title('数据提交与提取工具 V2.0 · MD5 / XLSX')
        root.geometry('850x510')
        root.minsize(720, 460)
        root.columnconfigure(0, weight=1)
        self.source = tk.StringVar()
        self.output = tk.StringVar()
        self.status = tk.StringVar(value='请选择数据目录与Excel保存位置。')
        self.details = tk.StringVar(value='尚未开始')
        self.current = tk.StringVar()
        self.events = queue.Queue()
        self.event = threading.Event()
        self.running = False
        self.result = None
        self.last_source = ''
        style = ttk.Style(root)
        if 'vista' in style.theme_names():
            style.theme_use('vista')
        style.configure('Title.TLabel', font=('Microsoft YaHei', 16, 'bold'))
        main = ttk.Frame(root, padding=22)
        main.grid(sticky='nsew')
        main.columnconfigure(0, weight=1)
        ttk.Label(main, text='数据提交与提取工具 V2.0', style='Title.TLabel').grid(sticky='w')
        ttk.Label(main, text='选择数据目录，递归计算MD5并生成Excel清单。只读源数据，不访问提交目录。', wraplength=720).grid(sticky='w', pady=(6,16))
        form = ttk.LabelFrame(main, text='目录与输出', padding=12)
        form.grid(sticky='ew')
        form.columnconfigure(0, weight=1)
        ttk.Label(form, text='数据目录（可直接粘贴 UNC 网络共享路径）').grid(row=0, column=0, sticky='w', columnspan=2)
        self.source_entry = ttk.Entry(form, textvariable=self.source)
        self.source_entry.grid(row=1,column=0,sticky='ew',pady=(5,12),padx=(0,8))
        self.source_button = ttk.Button(form,text='浏览目录…',command=self.choose_source)
        self.source_button.grid(row=1,column=1,pady=(5,12))
        ttk.Label(form,text='保存为 XLSX').grid(row=2,column=0,sticky='w')
        self.output_entry = ttk.Entry(form,textvariable=self.output)
        self.output_entry.grid(row=3,column=0,sticky='ew',padx=(0,8))
        self.output_button = ttk.Button(form,text='选择保存…',command=self.choose_output)
        self.output_button.grid(row=3,column=1)
        self.source_entry.bind('<FocusOut>', self.source_edited)
        panel = ttk.LabelFrame(main,text='运行状态',padding=12)
        panel.grid(sticky='ew',pady=15)
        panel.columnconfigure(0,weight=1)
        ttk.Label(panel,textvariable=self.status).grid(sticky='w')
        self.bar = ttk.Progressbar(panel,mode='determinate',maximum=100)
        self.bar.grid(sticky='ew',pady=10)
        ttk.Label(panel,textvariable=self.details,wraplength=700).grid(sticky='w')
        ttk.Label(panel,textvariable=self.current,wraplength=700,foreground='#666666').grid(sticky='w',pady=(7,0))
        actions = ttk.Frame(main)
        actions.grid(sticky='ew')
        self.go = ttk.Button(actions,text='开始生成 Excel',command=self.start)
        self.go.pack(side='left',ipadx=12,ipady=4)
        self.stop = ttk.Button(actions,text='取消',command=self.cancel,state='disabled')
        self.stop.pack(side='left',padx=8)
        self.extract_btn = ttk.Button(actions,text='按Excel提取数据',command=lambda: ExtractDialog(root))
        self.extract_btn.pack(side='left',padx=8,ipadx=8,ipady=4)
        self.open_btn = ttk.Button(actions,text='打开保存位置',command=self.open_folder,state='disabled')
        self.open_btn.pack(side='right')
        ttk.Label(main,text='清单字段：提交相对路径 / MD5 / 字节数 / 源数据完整路径',foreground='#666666').grid(sticky='w',pady=(12,0))
        root.protocol('WM_DELETE_WINDOW',self.close)
        root.after(100,self.poll)

    def suggest(self, source):
        name = PureWindowsPath(source.strip().strip('"').rstrip('/\\')).name or '数据集'
        stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        # A frozen one-file program's __file__ points at a temporary directory.
        home = Path(sys.executable if getattr(sys,'frozen',False) else __file__).resolve().parent
        return str(home / f'{name}_提交表_{stamp}.xlsx')

    def source_edited(self, _=None):
        new = self.source.get().strip()
        if new != self.last_source:
            self.last_source = new
            if new:
                self.output.set(self.suggest(new))

    def choose_source(self):
        chosen = filedialog.askdirectory(title='选择数据目录',mustexist=True)
        if chosen:
            self.source.set(os.path.normpath(chosen))
            self.source_edited()

    def choose_output(self):
        self.source_edited()
        current = Path(self.output.get() or self.suggest(self.source.get()))
        chosen = filedialog.asksaveasfilename(title='保存Excel提交表',defaultextension='.xlsx',filetypes=[('Excel工作簿','*.xlsx')],initialdir=str(current.parent),initialfile=current.name)
        if chosen:
            self.output.set(chosen)

    def start(self):
        if self.running:
            return
        self.source_edited()
        source = self.source.get().strip().strip('"')
        output = self.output.get().strip().strip('"')
        if not source or not output:
            messagebox.showwarning('提示','请选择数据目录和Excel保存位置。')
            return
        self.running = True
        self.event.clear()
        self.result = None
        for w in (self.source_entry,self.output_entry,self.source_button,self.output_button,self.go,self.open_btn,self.extract_btn):
            w.configure(state='disabled')
        self.stop.configure(state='normal')
        self.status.set('正在扫描目录…')
        self.details.set('读取文件名及大小')
        self.current.set('')
        self.bar.configure(mode='indeterminate')
        self.bar.start(12)
        def worker():
            try:
                self.events.put(('done',generate(source,output,self.event,self.events.put)))
            except Cancelled as e:
                self.events.put(('cancel',str(e)))
            except Exception as e:
                self.events.put(('error',str(e)))
        threading.Thread(target=worker,daemon=True).start()

    def cancel(self):
        self.event.set()
        self.status.set('正在取消…')
        self.stop.configure(state='disabled')

    def finish(self):
        self.bar.stop()
        self.bar.configure(mode='determinate')
        self.running = False
        for w in (self.source_entry,self.output_entry,self.source_button,self.output_button,self.go,self.extract_btn):
            w.configure(state='normal')
        self.stop.configure(state='disabled')

    def poll(self):
        try:
            while True:
                msg = self.events.get_nowait()
                kind = msg[0]
                if kind == 'scan':
                    self.details.set(f'已发现 {msg[1]:,} 个文件，{gib(msg[2])}')
                elif kind == 'start':
                    self.bar.stop()
                    self.bar.configure(mode='determinate',value=0)
                    self.status.set('正在计算MD5并写入Excel…')
                    self.details.set(f'0 / {msg[1]:,} 文件 | {gib(msg[2])}')
                elif kind == 'progress':
                    _,i,total,b,bt,name,sec = msg
                    pct = b/bt*100 if bt else i/total*100
                    self.bar['value'] = min(100,pct)
                    self.details.set(f'{i:,} / {total:,} 文件 | {gib(b)} / {gib(bt)} | {pct:.1f}% | {b/max(sec,.001)/1024**2:.1f} MiB/s')
                    self.current.set(f'当前文件：{name}')
                elif kind == 'saving':
                    self.status.set('正在保存Excel并复核目录…')
                elif kind == 'done':
                    self.finish()
                    self.result = msg[1]
                    r = self.result
                    self.bar['value']=100
                    self.status.set('生成成功')
                    self.details.set(f'文件数：{r["files"]:,} | 容量：{gib(r["bytes"])} | 重复额外文件：{r["duplicates"]:,} | 耗时：{r["seconds"]:.1f}s')
                    self.current.set(r['path'])
                    self.open_btn.configure(state='normal')
                    messagebox.showinfo('完成',f'已生成Excel提交表。\n文件数：{r["files"]:,}\n{r["path"]}')
                elif kind in ('error','cancel'):
                    self.finish()
                    self.bar['value']=0
                    self.status.set('生成失败' if kind=='error' else '已取消')
                    self.details.set(msg[1])
                    self.current.set('')
                    if kind=='error':
                        messagebox.showerror('生成失败',msg[1])
        except queue.Empty:
            pass
        self.root.after(100,self.poll)

    def open_folder(self):
        if self.result:
            try:
                os.startfile(str(Path(self.result['path']).parent))
            except Exception as e:
                messagebox.showerror('无法打开目录',str(e))

    def close(self):
        if self.running:
            if messagebox.askyesno('任务运行中','取消任务？完成取消后再关闭窗口。'):
                self.cancel()
            return
        self.root.destroy()

if __name__ == '__main__':
    root = tk.Tk()
    App(root)
    root.mainloop()
