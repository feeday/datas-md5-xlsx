# -*- coding: utf-8 -*-
"""Restore files from an XLSX submission manifest, without overwriting data."""
import os
import re
import csv
import stat
import time
import queue
import hashlib
import tempfile
import threading
from pathlib import Path, PureWindowsPath
from collections import Counter
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from openpyxl import load_workbook

HEADERS = ('提交相对路径', 'MD5', '字节数', '源数据完整路径')
BLOCK = 8 * 1024 * 1024

class Stopped(Exception):
    pass

def check(cancel):
    if cancel.is_set():
        raise Stopped()

def parts_for(value):
    if not isinstance(value, str) or not value:
        raise ValueError('相对路径为空')
    p = PureWindowsPath(value)
    parts = p.parts
    if p.anchor or not parts or any(x in ('..', '.') for x in re.split(r'[\\/]', value)):
        raise ValueError(f'不安全的相对路径：{value}')
    for x in parts:
        if re.search(r'[<>:"|?*\x00-\x1f]', x) or x.endswith((' ', '.')) or PureWindowsPath(x).is_reserved():
            raise ValueError(f'非法Windows文件名：{value}')
    return parts

def read_manifest(path, cancel):
    book = load_workbook(path, read_only=True, data_only=False)
    records, seen, parents = [], set(), set()
    try:
        for sheet in book:
            rows = sheet.iter_rows(values_only=True)
            header = next(rows, ())
            if not all(h in header for h in HEADERS):
                if sheet.title.startswith('提交明细'):
                    raise ValueError(f'{sheet.title}缺少必需列：{HEADERS}')
                continue
            cols = [header.index(h) for h in HEADERS]
            for line, row in enumerate(rows, 2):
                check(cancel)
                if not any(v is not None for v in row):
                    continue
                try:
                    rel, md5, size, source = (row[i] if i < len(row) else None for i in cols)
                    parts = parts_for(rel)
                    if not isinstance(md5, str) or not re.fullmatch(r'[0-9a-fA-F]{32}', md5):
                        raise ValueError('MD5必须是32位十六进制文本')
                    if isinstance(size, bool) or not isinstance(size, (int, float)) or size < 0 or size != int(size):
                        raise ValueError('字节数必须是非负整数')
                    if not isinstance(source, str) or not Path(source).is_absolute():
                        raise ValueError('源数据路径必须为绝对路径')
                    key = tuple(x.casefold() for x in parts)
                    if key in seen or key in parents or any(key[:i] in seen for i in range(1, len(key))):
                        raise ValueError('重复或冲突的目标路径')
                    seen.add(key)
                    parents.update(key[:i] for i in range(1, len(key)))
                    records.append((rel, parts, md5.lower(), int(size), source))
                except Exception as e:
                    raise ValueError(f'{sheet.title} 第{line}行：{e}') from e
    finally:
        book.close()
    if not records:
        raise ValueError('没有找到有效的提交明细。')
    return records

def is_link(p):
    st = p.lstat()
    return stat.S_ISLNK(st.st_mode) or bool(getattr(st, 'st_file_attributes', 0) & getattr(stat, 'FILE_ATTRIBUTE_REPARSE_POINT', 0x400))

def destination(root, parts):
    p = root
    for name in parts:
        p = p / name
        if os.path.lexists(p) and is_link(p):
            raise ValueError(f'目标路径含链接或重解析点：{p}')
    if root not in p.resolve().parents:
        raise ValueError('目标文件超出指定目录')
    return p

def digest(path, cancel):
    if not path.is_file() or is_link(path):
        raise ValueError(f'不是普通文件：{path}')
    h, n = hashlib.md5(), 0
    with path.open('rb') as f:
        while True:
            check(cancel)
            b = f.read(BLOCK)
            if not b:
                break
            h.update(b)
            n += len(b)
    return n, h.hexdigest()

def source_root(source, parts):
    p = Path(source)
    # The original generator records relative paths under the selected directory.
    if len(p.parts) > len(parts) and tuple(x.casefold() for x in p.parts[-len(parts):]) == tuple(x.casefold() for x in parts):
        for _ in parts:
            p = p.parent
        return p
    return None

def copy_verified(src, dst, size, md5, cancel, progress):
    if not src.is_file() or is_link(src):
        raise FileNotFoundError(f'源文件不可用：{src}')
    if src.stat().st_size != size:
        raise ValueError(f'源文件大小不符：{src}')
    dst.parent.mkdir(parents=True, exist_ok=True)
    fd, name = tempfile.mkstemp(prefix='.extract_', suffix='.part', dir=dst.parent)
    tmp = Path(name)
    try:
        with os.fdopen(fd, 'wb') as out, src.open('rb') as f:
            h, n = hashlib.md5(), 0
            while True:
                check(cancel)
                b = f.read(BLOCK)
                if not b:
                    break
                out.write(b)
                h.update(b)
                n += len(b)
                progress(n)
        if (n, h.hexdigest()) != (size, md5):
            raise ValueError(f'源文件MD5不符：{src}')
        if digest(tmp, cancel) != (size, md5):
            raise ValueError('写入后MD5校验失败')
        check(cancel)
        if os.path.lexists(dst):
            raise FileExistsError(f'目标文件已存在，未覆盖：{dst}')
        # Windows rename is exclusive; POSIX hard link provides equivalent no-clobber behavior.
        if os.name == 'nt':
            tmp.rename(dst)
        else:
            os.link(tmp, dst)
    finally:
        tmp.unlink(missing_ok=True)

def extract(manifest, output, fallback, cancel, notify):
    manifest = Path(manifest).resolve(strict=True)
    root = Path(output).resolve(strict=True)
    alt = Path(fallback).resolve(strict=True) if fallback else None
    if not root.is_dir() or (alt is not None and not alt.is_dir()):
        raise ValueError('请选择有效的目录')
    records = read_manifest(manifest, cancel)
    for _, parts, _, _, src in records:
        check(cancel)
        base = source_root(src, parts)
        if base is not None:
            # Do not resolve remote source roots: the original NAS may be offline.
            if root == base or base in root.parents:
                raise ValueError('提取目录不能位于原始数据目录内')
    if alt is not None and (root == alt or alt in root.parents):
        raise ValueError('提取目录不能位于备用源目录内')
    total = sum(r[3] for r in records)
    notify(('ready', len(records), total))
    results, counts = [], Counter()
    done, start, last = 0, time.monotonic(), 0.0
    stopped = False
    for i, (rel, parts, md5, size, src) in enumerate(records):
        used, status, detail = src, '', ''
        def report(n=0):
            nonlocal last
            now = time.monotonic()
            if now-last >= .15:
                notify(('progress', i, len(records), done+n, total, rel, now-start))
                last = now
        try:
            check(cancel)
            dst = destination(root, parts)
            if os.path.lexists(dst):
                if digest(dst, cancel) == (size, md5):
                    status, detail = '已存在且一致', '跳过，不重复复制'
                else:
                    raise ValueError('目标已存在但内容不一致，未覆盖')
            else:
                candidates = [Path(src)]
                if alt is not None:
                    other = alt.joinpath(*parts)
                    if other != candidates[0]:
                        candidates.append(other)
                errors = []
                for candidate in candidates:
                    check(cancel)
                    used = str(candidate)
                    try:
                        copy_verified(candidate, dst, size, md5, cancel, report)
                        status, detail = '提取成功', '大小及MD5一致'
                        break
                    except Stopped:
                        raise
                    except Exception as e:
                        errors.append(str(e))
                if not status:
                    raise ValueError('；'.join(errors))
        except Stopped:
            stopped = True
            break
        except Exception as e:
            status, detail = '失败', str(e)
        counts[status] += 1
        results.append((rel, md5, size, src, used, status, detail))
        done += size
        notify(('progress', i+1, len(records), done, total, rel, time.monotonic()-start)) if (i+1 == len(records) or time.monotonic()-last >= .15) else None
    return {'total':len(records), 'counts':dict(counts), 'rows':results, 'cancelled':stopped, 'output':str(root)}

class ExtractDialog:
    def __init__(self, parent):
        self.win = win = tk.Toplevel(parent)
        win.title('按提交表提取数据 · MD5校验')
        win.geometry('850x520')
        win.minsize(720, 460)
        win.transient(parent)
        win.grab_set()
        win.protocol('WM_DELETE_WINDOW', self.close)
        self.manifest, self.output, self.fallback = tk.StringVar(), tk.StringVar(), tk.StringVar()
        self.status = tk.StringVar(value='选择提交表和目标目录。')
        self.detail = tk.StringVar(value='按表中相对路径恢复，已有相同文件跳过，不覆盖不同文件。')
        self.current = tk.StringVar()
        self.events = queue.Queue()
        self.cancel_event = threading.Event()
        self.running = False
        self.result = None
        self.inputs = []
        frame = ttk.Frame(win,padding=22)
        frame.pack(fill='both',expand=True)
        frame.columnconfigure(0,weight=1)
        ttk.Label(frame,text='按 Excel 提交表提取数据',font=('Microsoft YaHei',16,'bold')).grid(row=0,column=0,columnspan=2,sticky='w',pady=(0,12))
        specs = [
            ('提交表（XLSX）', self.manifest, self.choose_manifest),
            ('目标目录（可粘贴 UNC 路径）', self.output, lambda: self.choose_dir(self.output)),
            ('备用源目录（可选，原路径失效时按相对路径查找）', self.fallback, lambda: self.choose_dir(self.fallback))]
        for i,(label,var,fn) in enumerate(specs):
            ttk.Label(frame,text=label).grid(row=1+i*2,column=0,columnspan=2,sticky='w')
            entry=ttk.Entry(frame,textvariable=var)
            entry.grid(row=2+i*2,column=0,sticky='ew',pady=(4,12),padx=(0,8))
            btn=ttk.Button(frame,text='浏览…',command=fn)
            btn.grid(row=2+i*2,column=1,pady=(4,12))
            self.inputs.extend((entry,btn))
        panel=ttk.LabelFrame(frame,text='提取进度',padding=12)
        panel.grid(row=7,column=0,columnspan=2,sticky='ew',pady=(2,12))
        panel.columnconfigure(0,weight=1)
        ttk.Label(panel,textvariable=self.status).grid(sticky='w')
        self.bar=ttk.Progressbar(panel,maximum=100)
        self.bar.grid(sticky='ew',pady=8)
        ttk.Label(panel,textvariable=self.detail,wraplength=680).grid(sticky='w')
        ttk.Label(panel,textvariable=self.current,wraplength=680).grid(sticky='w',pady=(5,0))
        actions=ttk.Frame(frame)
        actions.grid(row=8,column=0,columnspan=2,sticky='ew')
        self.go=ttk.Button(actions,text='开始提取并校验',command=self.start)
        self.go.pack(side='left',ipadx=8,ipady=3)
        self.stop=ttk.Button(actions,text='取消',command=self.cancel,state='disabled')
        self.stop.pack(side='left',padx=8)
        self.save=ttk.Button(actions,text='导出提取结果 CSV',command=self.save_report,state='disabled')
        self.save.pack(side='right')
        ttk.Label(frame,text='仅提取清单中的文件；支持多工作表。源路径失效请连接设备或选择备用源目录。',wraplength=720).grid(row=9,column=0,columnspan=2,sticky='w',pady=(12,0))
        win.after(100,self.poll)

    def choose_manifest(self):
        value=filedialog.askopenfilename(parent=self.win,title='选择提交表',filetypes=[('Excel工作簿','*.xlsx')])
        if value: self.manifest.set(value)

    def choose_dir(self,var):
        value=filedialog.askdirectory(parent=self.win,mustexist=True)
        if value: var.set(os.path.normpath(value))

    def start(self):
        if self.running: return
        args=tuple(v.get().strip().strip('"') for v in (self.manifest,self.output,self.fallback))
        if not all(args[:2]):
            messagebox.showwarning('提示','请选择提交表和目标目录。',parent=self.win)
            return
        if not messagebox.askyesno('确认提取','将按提交表复制文件到指定目录，保留原目录结构，不覆盖已有不同文件。请确认清单来源可信、目标目录正确。',parent=self.win):
            return
        self.running=True
        self.cancel_event.clear()
        self.result=None
        self.save.configure(state='disabled')
        for w in self.inputs+[self.go]: w.configure(state='disabled')
        self.stop.configure(state='normal')
        self.status.set('正在读取及检查提交表…')
        self.bar.configure(mode='indeterminate')
        self.bar.start(12)
        self.current.set('')
        def worker():
            try:
                result=extract(*args,self.cancel_event,self.events.put)
                self.events.put(('done',result))
            except Stopped:
                self.events.put(('stopped',))
            except Exception as e:
                self.events.put(('error',str(e)))
        threading.Thread(target=worker,daemon=True).start()

    def cancel(self):
        self.cancel_event.set()
        self.status.set('正在取消…')
        self.stop.configure(state='disabled')

    def finish(self):
        self.running=False
        self.bar.stop()
        self.bar.configure(mode='determinate')
        self.stop.configure(state='disabled')
        for w in self.inputs+[self.go]: w.configure(state='normal')

    def poll(self):
        try:
            while True:
                m=self.events.get_nowait()
                if m[0]=='ready':
                    self.bar.stop()
                    self.bar.configure(mode='determinate',value=0)
                    self.status.set('正在提取并核对MD5…')
                    self.detail.set(f'共 {m[1]:,} 个文件，{m[2]/1024**3:.3f} GiB')
                elif m[0]=='progress':
                    _,i,n,b,total,rel,seconds=m
                    self.bar['value']=min(100,100*b/total if total else 100*i/n)
                    self.detail.set(f'已处理 {i:,}/{n:,} | {b/1024**3:.3f}/{total/1024**3:.3f} GiB | 耗时 {seconds:.1f}s')
                    self.current.set(rel)
                elif m[0]=='done':
                    self.finish()
                    self.result=m[1]
                    r=self.result
                    c=r['counts']
                    success,skip,fail=(c.get(k,0) for k in ('提取成功','已存在且一致','失败'))
                    pending=r['total']-success-skip-fail
                    title='已取消' if r['cancelled'] else ('部分提取失败' if fail else '全部提取并校验成功')
                    summary=f'总数 {r["total"]:,} | 成功 {success:,} | 跳过 {skip:,} | 失败 {fail:,} | 未处理 {pending:,}'
                    self.status.set(title)
                    self.detail.set(summary)
                    self.current.set(r['output'])
                    if not r['cancelled']: self.bar['value']=100
                    self.save.configure(state='normal')
                    if fail or pending: messagebox.showwarning(title,summary+'\n可导出提取结果查看原因。',parent=self.win)
                    else: messagebox.showinfo(title,summary,parent=self.win)
                elif m[0] in ('stopped','error'):
                    self.finish()
                    self.bar['value']=0
                    self.status.set('已取消' if m[0]=='stopped' else '提取失败')
                    self.detail.set('未开始复制。' if m[0]=='stopped' else m[1])
                    if m[0]=='error': messagebox.showerror('提取失败',m[1],parent=self.win)
        except queue.Empty:
            pass
        self.win.after(100,self.poll)

    def save_report(self):
        if not self.result: return
        initial='提取结果_'+datetime.now().strftime('%Y%m%d_%H%M%S')+'.csv'
        name=filedialog.asksaveasfilename(parent=self.win,defaultextension='.csv',filetypes=[('CSV','*.csv')],initialfile=initial)
        if not name: return
        try:
            with open(name,'x',encoding='utf-8-sig',newline='') as f:
                w=csv.writer(f)
                w.writerow([*HEADERS,'实际读取路径','状态','说明'])
                # Avoid formula execution when opening CSV in Excel.
                for row in self.result['rows']:
                    w.writerow([("'"+v if isinstance(v,str) and v.startswith(('=','+','-','@','\t','\r')) else v) for v in row])
            messagebox.showinfo('完成',name,parent=self.win)
        except Exception as e:
            messagebox.showerror('保存失败',str(e),parent=self.win)

    def close(self):
        if self.running:
            if messagebox.askyesno('任务运行中','取消提取？已校验成功的文件将保留。',parent=self.win): self.cancel()
            return
        self.win.destroy()
