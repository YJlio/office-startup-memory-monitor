import csv
import json
import os
import queue
import shutil
import subprocess
import sys
import threading
import time
import tkinter as tk
import winreg
import zipfile
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk

import psutil
import cloud_load
import engine
import workbook

BASE = Path(sys.executable if getattr(sys, 'frozen', False) else __file__).resolve().parent
NAMES = ['飞书', 'WorkBuddy', '豆包', '浏览器', 'Excel', 'PowerPoint']
CLOUD_DOCS = []  # 原公司业务文档链接已移除
SHORTCUTS = {'飞书': '飞书', 'WorkBuddy': 'WorkBuddy', '豆包': '豆包',
             '浏览器': 'Microsoft Edge', 'Excel': 'Excel', 'PowerPoint': 'PowerPoint'}
EXECUTABLES = {'飞书': ('feishu.exe', 'lark.exe'), 'WorkBuddy': ('workbuddy.exe',),
               '豆包': ('doubao.exe',), '浏览器': ('msedge.exe',),
               'Excel': ('excel.exe',), 'PowerPoint': ('powerpnt.exe',)}


def portable_path(path):
    path = os.path.expandvars(path)
    profile = os.environ.get('USERPROFILE', '')
    if path and profile:
        try:
            if os.path.commonpath([os.path.normcase(os.path.abspath(path)), os.path.normcase(os.path.abspath(profile))]) == os.path.normcase(os.path.abspath(profile)):
                relative = os.path.relpath(path, profile)
                return '%USERPROFILE%' if relative == '.' else '%USERPROFILE%' + os.sep + relative
        except ValueError:
            pass
    return path


def load_order():
    try:
        order = json.loads((BASE / '程序路径.json').read_text(encoding='utf-8')).get('_order')
        if isinstance(order, list) and all(isinstance(name, str) for name in order) and len(order) == len(NAMES) and set(order) == set(NAMES):
            return order
    except (OSError, ValueError, AttributeError):
        pass
    return NAMES.copy()


def prepare_excel_workbook():
    target = BASE / 'test.xlsx'
    if not target.exists():
        template = Path(getattr(sys, '_MEIPASS', BASE)) / 'test.xlsx'
        if not template.is_file():
            raise ValueError('找不到内置 test.xlsx 模板，请重新解压完整便携包。')
        shutil.copyfile(template, target)
    try:
        with zipfile.ZipFile(target) as archive:
            archive.getinfo('[Content_Types].xml')
            archive.getinfo('xl/workbook.xml')
    except (OSError, KeyError, zipfile.BadZipFile) as exc:
        raise ValueError('无法读取工具目录里的 test.xlsx，请检查文件是否可用。') from exc
    return str(target)


def prepare_powerpoint_file():
    target = BASE / 'test.pptx'
    if not target.exists():
        template = Path(getattr(sys, '_MEIPASS', BASE)) / 'test.pptx'
        if not template.is_file():
            raise ValueError('找不到 test.pptx 模板，请重新解压完整便携包。')
        shutil.copyfile(template, target)
    try:
        with zipfile.ZipFile(target) as archive:
            archive.getinfo('[Content_Types].xml')
            archive.getinfo('ppt/presentation.xml')
    except (OSError, KeyError, zipfile.BadZipFile) as exc:
        raise ValueError('工具目录里的 test.pptx 无法识别，请检查文件。') from exc
    return str(target)


def registered_paths():
    paths = []
    for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
        for view in (winreg.KEY_WOW64_64KEY, winreg.KEY_WOW64_32KEY):
            for base in (r'SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths',
                         r'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall'):
                try:
                    with winreg.OpenKey(hive, base, 0, winreg.KEY_READ | view) as key:
                        for i in range(winreg.QueryInfoKey(key)[0]):
                            try:
                                with winreg.OpenKey(key, winreg.EnumKey(key, i)) as entry:
                                    for field in ('', 'DisplayIcon', 'InstallLocation'):
                                        try:
                                            value = winreg.QueryValueEx(entry, field)[0]
                                            if isinstance(value, str):
                                                paths.append(os.path.expandvars(value.strip().strip('"').split(',')[0].strip('"')))
                                        except OSError:
                                            pass
                            except OSError:
                                pass
                except OSError:
                    pass
    return paths


def discover():
    script = r'''[Console]::OutputEncoding=[Text.Encoding]::UTF8
$s=New-Object -ComObject WScript.Shell
$dirs=@("$env:APPDATA\Microsoft\Windows\Start Menu\Programs", "$env:ProgramData\Microsoft\Windows\Start Menu\Programs")
$links=@($dirs | ForEach-Object { Get-ChildItem -LiteralPath $_ -Filter '*.lnk' -Recurse -ErrorAction SilentlyContinue } | ForEach-Object { $l=$s.CreateShortcut($_.FullName); [pscustomobject]@{name=$_.BaseName;path=$l.TargetPath} })
ConvertTo-Json -InputObject $links -Compress'''
    try:
        result = subprocess.run(['powershell.exe', '-NoProfile', '-NonInteractive', '-Command', script],
                                capture_output=True, encoding='utf-8', timeout=20,
                                creationflags=subprocess.CREATE_NO_WINDOW, check=True)
        shortcuts = json.loads(result.stdout.lstrip('\ufeff'))
    except (OSError, ValueError, subprocess.SubprocessError):
        shortcuts = []
    registered = registered_paths()
    roots = [os.environ.get(k, '') for k in ('LOCALAPPDATA', 'PROGRAMFILES', 'PROGRAMFILES(X86)')]
    locations = {
        '飞书': ('Feishu', 'Lark'), 'WorkBuddy': ('WorkBuddy',), '豆包': ('Doubao', 'ByteDance\\Doubao'),
        '浏览器': ('Microsoft\\Edge\\Application',),
        'Excel': ('Microsoft Office\\root\\Office16',), 'PowerPoint': ('Microsoft Office\\root\\Office16',),
    }
    found = {}
    for name in NAMES:
        candidates = [x['path'] for x in shortcuts if x['name'].casefold() == SHORTCUTS[name].casefold()]
        for value in registered:
            if os.path.basename(value).casefold() in EXECUTABLES[name]:
                candidates.append(value)
            elif os.path.isdir(value):
                candidates.extend(os.path.join(value, exe) for exe in EXECUTABLES[name])
        if name == '豆包':
            candidates.append(r'D:\LenovoSoftstore\Install\doubao\Doubao.exe')
        candidates.extend(os.path.join(root, folder, exe) for root in roots if root
                          for folder in locations[name] for exe in EXECUTABLES[name])
        found[name] = portable_path(next((p for p in candidates if os.path.isfile(p)), ''))
    return found


def browser_windows(path, tracked, known):
    pids = engine.refresh_tree(tracked)
    return [(h, p, t) for h, p, t in engine.windows()
            if (h, p) not in known and (p in pids or engine.matching_process(p, path))]


def launch_more_browser(path, tracked, timeout=60, urls=None):
    results = []
    for url in (urls if urls is not None else ['https://www.baidu.com'] * 3):
        known = {(h, p) for h, p, _ in engine.windows()}
        start = time.perf_counter()
        args = ['-new-window', url] if Path(path).name.lower() == 'firefox.exe' else ['--new-window', url]
        try:
            proc = subprocess.Popen([path, *args], cwd=os.path.dirname(path))
            threading.Thread(target=proc.wait, daemon=True).start()
            try:
                tracked[proc.pid] = psutil.Process(proc.pid)
            except psutil.NoSuchProcess:
                pass
            while time.perf_counter() - start < timeout:
                found = browser_windows(path, tracked, known)
                if found:
                    h, pid, title = found[0]
                    tracked[pid] = psutil.Process(pid)
                    results.append({'status': '成功', 'elapsed_ms': (time.perf_counter() - start) * 1000, 'title': title, 'hwnd': h, 'started': start})
                    break
                time.sleep(0.05)
            else:
                results.append({'status': '超时', 'note': '未识别到新浏览器窗口'})
                break
        except (OSError, psutil.Error) as exc:
            results.append({'status': '启动失败', 'note': str(exc)})
            break
    return results


def stop_existing(path):
    processes = []
    for pid in engine.existing(path):
        try:
            processes.append(psutil.Process(pid))
        except psutil.NoSuchProcess:
            pass
    errors = []
    for proc in processes:
        try:
            proc.terminate()
        except psutil.NoSuchProcess:
            pass
        except (psutil.AccessDenied, OSError) as exc:
            errors.append(str(exc))
    _, alive = psutil.wait_procs(processes, timeout=10)
    if alive or errors:
        return len(processes), '无法结束已有进程，请检查权限或手动关闭。'
    return len(processes), ''


def sample(groups, total_ram=None):
    total_ram = total_ram or psutil.virtual_memory().total
    claimed = set()
    for group in groups:
        if group.get('skip_memory'):
            continue
        if group['row']['status'] in ('已运行', '启动失败', '已取消', '未测试', '关闭失败'):
            continue
        tracked = group['tracked']
        for pid in engine.existing(group['path']):
            try:
                tracked[pid] = psutil.Process(pid)
            except psutil.NoSuchProcess:
                pass
        pids = engine.refresh_tree(tracked)
        amount, denied, overlap = 0, 0, 0
        for pid in pids:
            try:
                proc = tracked[pid]
                identity = (pid, proc.create_time())
                if identity in claimed:
                    overlap += 1
                    continue
                amount += proc.memory_info().rss
                claimed.add(identity)
            except psutil.NoSuchProcess:
                continue
            except (psutil.AccessDenied, OSError):
                denied += 1
        group.update(processes=len(pids),
                     sample_note=('部分进程无权读取；' if denied else '') + ('共享进程已计入其他项；' if overlap else '') + ('未识别到运行进程；' if not pids else ''))
        if pids and denied < len(pids):
            group.update(bytes=amount, percent=amount / total_ram * 100)
    return total_ram


def save_results(groups, total_ram, sample_time, system_memory=None, person=None, power=''):
    directory = BASE / '测试结果'
    directory.mkdir(exist_ok=True)
    path = directory / ('启动与内存_' + datetime.now().strftime('%Y%m%d_%H%M%S_%f') + '.csv')
    fields = ['软件', '启动状态', '启动时间_秒', '三次启动时间_秒', '平均启动时间_秒', '浏览器各窗口启动时间_秒', '云文档内容显示时间_秒', '内存_MiB', '占物理内存_%', '采样进程数', '备注', '程序路径', '采样时间', '测试人员', '测试部门', '用电状态']
    def safe(value):
        return "'" + value if isinstance(value, str) and value.lstrip().startswith(('=', '+', '-', '@')) else value
    with path.open('w', encoding='utf-8-sig', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=fields)
        writer.writeheader()
        for g in groups:
            row = g['row']
            windows = g.get('browser_results', [])
            trials = g.get('trials', [])
            values = {'软件': g['name'], '启动状态': row['status'],
                      '启动时间_秒': round(row['elapsed_ms'] / 1000, 3) if not trials and row.get('elapsed_ms') is not None else '',
                      '三次启动时间_秒': '；'.join(f"第{i+1}次: {r['elapsed_ms']/1000:.3f}" if r.get('status') == '成功' else f"第{i+1}次: {r['status']}" for i, r in enumerate(trials)),
                      '平均启动时间_秒': round(sum(r['elapsed_ms'] for r in trials)/len(trials)/1000, 3) if len(trials) == 3 and all(r['status'] == '成功' for r in trials) else '',
                      '浏览器各窗口启动时间_秒': '；'.join(f"窗口{i+1}: {r.get('elapsed_ms', 0)/1000:.3f}" if r.get('status') == '成功' else f"窗口{i+1}: {r['status']}" for i, r in enumerate(windows)),
                      '云文档内容显示时间_秒': '；'.join(f"{name}: {r['elapsed_ms']/1000:.3f}" if r.get('status') == '成功' else f"{name}: {r['status']}" for name, r in g.get('document_results', [])),
                      '内存_MiB': round(g['bytes'] / 1048576, 1) if 'bytes' in g else '',
                      '占物理内存_%': round(g['percent'], 2) if 'percent' in g else '',
                      '采样进程数': g.get('processes', ''), '备注': row.get('note', '') + g.get('sample_note', ''),
                      '程序路径': g['path'], '采样时间': sample_time,
                      '测试人员': person[2] if person else '', '测试部门': person[3] if person else '', '用电状态': power}
            writer.writerow({k: safe(v) for k, v in values.items()})
        amount = sum(g.get('bytes', 0) for g in groups)
        writer.writerow({'软件': '已采集项目合计', '内存_MiB': round(amount / 1048576, 1),
                         '占物理内存_%': round(amount / total_ram * 100, 2), '采样时间': sample_time,
                         '备注': '进程工作集之和；共享内存可能重复，未成功或未采集项目不完整',
                         '测试人员': safe(person[2]) if person else '', '测试部门': safe(person[3]) if person else '', '用电状态': power})
        if system_memory:
            writer.writerow({'软件': '系统总内存占用', '内存_MiB': round((system_memory.total - system_memory.available) / 1048576, 1),
                             '占物理内存_%': system_memory.percent, '采样时间': sample_time,
                             '备注': '整机物理内存使用量，包含系统及其他程序',
                             '测试人员': safe(person[2]) if person else '', '测试部门': safe(person[3]) if person else '', '用电状态': power})
    return path


class App:
    def __init__(self, root):
        self.root = root
        root.title('办公软件启动与内存统计')
        root.geometry('1150x800')
        self.events = queue.Queue()
        self.order = load_order()
        self.dragged = None
        self.drag_start_order = None
        self.paths = {name: tk.StringVar() for name in NAMES}
        self.selected = {name: tk.BooleanVar(value=True) for name in NAMES}
        self.cloud_selected = tk.BooleanVar(value=False)
        self.sheet_path = tk.StringVar(value=str(BASE / '未命名表格.xlsx'))
        self.person = tk.StringVar()
        self.power = tk.StringVar()
        self.records = []
        self.sheet_name = ''
        self.status = tk.StringVar(value='正在查找程序，请检查路径；浏览器将打开 4 个百度窗口。')
        frame = ttk.Frame(root, padding=12)
        frame.pack(fill='both', expand=True)
        ttk.Label(frame, text='测试前请保存工作：开始后会强制结束所选软件的已有进程，再重新打开。').pack(anchor='w')
        people_frame = ttk.Frame(frame)
        people_frame.pack(fill='x', pady=(8, 2))
        ttk.Label(people_frame, text='人员表格', width=13).grid(row=0, column=0, sticky='w')
        ttk.Entry(people_frame, textvariable=self.sheet_path, state='readonly').grid(row=0, column=1, sticky='ew', padx=4)
        self.sheet_button = ttk.Button(people_frame, text='选择表格', command=self.choose_workbook)
        self.sheet_button.grid(row=0, column=2)
        ttk.Label(people_frame, text='当前人员', width=13).grid(row=1, column=0, sticky='w', pady=5)
        self.person_box = ttk.Combobox(people_frame, textvariable=self.person, state='readonly')
        self.person_box.grid(row=1, column=1, sticky='ew', padx=4)
        self.add_button = ttk.Button(people_frame, text='添加人员', command=self.add_person)
        self.add_button.grid(row=1, column=2)
        ttk.Label(people_frame, text='用电状态', width=13).grid(row=2, column=0, sticky='w')
        self.power_box = ttk.Combobox(people_frame, textvariable=self.power, values=('插电', '不插电'), state='readonly')
        self.power_box.grid(row=2, column=1, sticky='ew', padx=4)
        people_frame.columnconfigure(1, weight=1)
        ttk.Label(frame, text='拖动 ☰ 调整软件顺序；也可选中手柄后按 ↑ / ↓。').pack(anchor='w', pady=(8, 0))
        config = ttk.Frame(frame)
        config.pack(fill='x', pady=8)
        self.order_widgets = {}
        for name in NAMES:
            handle = ttk.Label(config, text='☰', cursor='fleur', padding=(5, 2), takefocus=True)
            handle.bind('<ButtonPress-1>', lambda event, n=name: self.begin_drag(n))
            handle.bind('<B1-Motion>', lambda event: self.drag_to(event.y_root))
            handle.bind('<ButtonRelease-1>', lambda event: self.end_drag())
            handle.bind('<Up>', lambda event, n=name: self.shift_order(n, -1))
            handle.bind('<Down>', lambda event, n=name: self.shift_order(n, 1))
            self.order_widgets[name] = (handle, ttk.Checkbutton(config, text=name, variable=self.selected[name], width=13),
                                        ttk.Entry(config, textvariable=self.paths[name]),
                                        ttk.Button(config, text='选择 EXE', command=lambda n=name: self.pick(n)))
        self.layout_order()
        config.columnconfigure(2, weight=1)
        ttk.Checkbutton(frame, text='云文档测试暂不可用（已移除原业务链接）', variable=self.cloud_selected, state='disabled').pack(anchor='w')
        self.start_button = ttk.Button(frame, text='开始测试', command=self.start, state='disabled')
        self.start_button.pack(anchor='w', pady=4)
        self.tree = ttk.Treeview(frame, columns=('status', 'time', 'memory', 'percent', 'note'), show='tree headings', height=9)
        for col, title, width in [('#0', '软件', 120), ('status', '状态', 95), ('time', '启动时间（秒）', 230), ('memory', '内存（MiB）', 120), ('percent', '占物理内存', 115), ('note', '说明', 410)]:
            self.tree.heading(col, text=title)
            self.tree.column(col, width=width, stretch=True)
        self.tree.pack(fill='both', expand=True, pady=8)
        ttk.Label(frame, textvariable=self.status, wraplength=1100).pack(anchor='w')
        if Path(self.sheet_path.get()).is_file():
            self.load_people(self.sheet_path.get())
        threading.Thread(target=self.find_paths, daemon=True).start()
        root.after(100, self.poll)

    def layout_order(self):
        for row, name in enumerate(self.order):
            for column, widget in enumerate(self.order_widgets[name]):
                widget.grid(row=row, column=column, sticky='ew' if column == 2 else 'w', padx=4 if column == 2 else 0, pady=3)

    def begin_drag(self, name):
        if str(self.start_button['state']) != 'disabled':
            self.dragged = name
            self.drag_start_order = self.order.copy()

    def drag_to(self, y):
        if self.dragged:
            target = min(range(len(self.order)), key=lambda i: abs(y - (self.order_widgets[self.order[i]][0].winfo_rooty() + self.order_widgets[self.order[i]][0].winfo_height() / 2)))
            old = self.order.index(self.dragged)
            if target != old:
                self.order.insert(target, self.order.pop(old))
                self.layout_order()

    def end_drag(self):
        changed = self.dragged and self.drag_start_order != self.order
        self.dragged = None
        self.drag_start_order = None
        if changed:
            self.save_order()

    def save_order(self):
        path = BASE / '程序路径.json'
        try:
            settings = json.loads(path.read_text(encoding='utf-8')) if path.exists() else {}
            if not isinstance(settings, dict):
                raise ValueError('程序设置格式不正确')
            settings['_order'] = self.order
            path.write_text(json.dumps(settings, ensure_ascii=False, indent=2), encoding='utf-8')
            self.status.set('启动顺序已自动保存。')
        except (OSError, ValueError) as exc:
            self.status.set('启动顺序保存失败：' + str(exc))

    def shift_order(self, name, amount):
        if str(self.start_button['state']) != 'disabled':
            old = self.order.index(name)
            target = max(0, min(len(self.order) - 1, old + amount))
            self.order.insert(target, self.order.pop(old))
            self.layout_order()
            if target != old:
                self.save_order()
        return 'break'

    def load_people(self, path, selected=None):
        try:
            sheet, records = workbook.people(path)
        except (OSError, ValueError, KeyError) as exc:
            messagebox.showerror('无法读取人员表格', str(exc))
            return False
        self.sheet_path.set(path)
        self.sheet_name, self.records = sheet, records
        self.refresh_people(selected)
        return True

    def refresh_people(self, selected=None):
        labels = [f'{p[2]}（{p[3] or "未填部门"}，' + (f'第{p[1]}行）' if p[1] else '新增待保存）') for p in self.records]
        self.person_box['values'] = labels
        self.person.set('')
        if selected in self.records:
            self.person_box.current(self.records.index(selected))

    def choose_workbook(self):
        path = filedialog.askopenfilename(title='选择人员表格', filetypes=[('Excel 工作簿', '*.xlsx')])
        if path:
            self.load_people(path)

    def add_person(self):
        if not self.sheet_name:
            messagebox.showerror('请先选择表格', '请选择包含人员信息的 Excel 表格。')
            return
        name = simpledialog.askstring('添加人员', '请输入姓名：', parent=self.root)
        if name is None:
            return
        name = name.strip()
        if not name:
            messagebox.showerror('无法添加', '姓名不能为空。')
            return
        department = simpledialog.askstring('添加人员', '请输入部门（可留空）：', parent=self.root)
        if department is None:
            return
        department = department.strip()
        if any(p[2:] == (name, department) for p in self.records):
            messagebox.showerror('无法添加', '相同姓名和部门已存在，请直接选择。')
            return
        person = (self.sheet_name, 0, name, department)
        self.records.append(person)
        self.refresh_people(person)

    def find_paths(self):
        paths = discover()
        try:
            saved = json.loads((BASE / '程序路径.json').read_text(encoding='utf-8'))
            paths.update({k: portable_path(v) for k, v in saved.items() if k in NAMES and isinstance(v, str) and os.path.isfile(os.path.expandvars(v))
                          and (k != '浏览器' or Path(os.path.expandvars(v)).name.lower() == 'msedge.exe')})
        except (OSError, ValueError):
            pass
        self.events.put(('paths', paths))

    def pick(self, name):
        path = filedialog.askopenfilename(title='选择 ' + name + ' 的 EXE', filetypes=[('应用程序', '*.exe')])
        if path:
            self.paths[name].set(portable_path(path))

    def start(self):
        selected_index = self.person_box.current()
        if selected_index < 0 or selected_index >= len(self.records):
            messagebox.showerror('请选择人员', '请选择当前测试人员，或先添加人员。')
            return
        person = self.records[selected_index]
        power = self.power.get()
        if power not in ('插电', '不插电'):
            messagebox.showerror('请选择用电状态', '请选择本次测试为插电还是不插电。')
            return
        sheet_path = self.sheet_path.get()
        paths = {n: os.path.expandvars(self.paths[n].get().strip().strip('"')) if self.selected[n].get() else '' for n in self.order}
        active = {n: p for n, p in paths.items() if self.selected[n].get()}
        if self.cloud_selected.get():
            messagebox.showerror('云文档不可用', '本清理版本未配置云文档测试。')
            return
        cloud_path = os.path.expandvars(self.paths['浏览器'].get().strip().strip('"')) if self.cloud_selected.get() else ''
        if cloud_path and not paths['浏览器']:
            active['云文档（Edge）'] = cloud_path
        if self.cloud_selected.get() and not cloud_path:
            messagebox.showerror('请检查浏览器', '测试云文档需要选择 Microsoft Edge 的 msedge.exe。')
            return
        if not active:
            messagebox.showerror('请选择软件', '请至少勾选一个需要测试的软件。')
            return
        bad = [n for n, p in active.items() if not os.path.isfile(p) or Path(p).suffix.lower() != '.exe']
        if bad:
            messagebox.showerror('请检查程序路径', '请选择有效的 EXE：' + '、'.join(bad))
            return
        if len({engine.normalized(p) for p in active.values()}) != len(active):
            messagebox.showerror('请检查程序路径', '不同软件不能使用同一个 EXE，否则无法区分各自内存。')
            return
        if getattr(sys, 'frozen', False) and any(engine.normalized(p) == engine.normalized(sys.executable) for p in active.values()):
            messagebox.showerror('请检查程序路径', '不能把本工具自身作为测试对象。')
            return
        browser = Path(paths['浏览器'] or cloud_path).name.lower()
        if (paths['浏览器'] or cloud_path) and browser != 'msedge.exe':
            messagebox.showerror('请检查浏览器', '请选择 Microsoft Edge 的 msedge.exe。')
            return
        excel_file = None
        if paths['Excel']:
            try:
                excel_file = prepare_excel_workbook()
            except (OSError, ValueError) as exc:
                messagebox.showerror('无法准备 Excel 测试文件', str(exc))
                return
        ppt_file = None
        if paths['PowerPoint']:
            try:
                ppt_file = prepare_powerpoint_file()
            except (OSError, ValueError) as exc:
                messagebox.showerror('无法准备 PowerPoint 测试文件', str(exc))
                return
        try:
            settings = {n: portable_path(self.paths[n].get().strip().strip('"')) for n in NAMES}
            settings['_order'] = self.order
            (BASE / '程序路径.json').write_text(json.dumps(settings, ensure_ascii=False, indent=2), encoding='utf-8')
        except OSError as exc:
            messagebox.showerror('无法保存路径', str(exc))
            return
        self.start_button.config(state='disabled')
        self.sheet_button.config(state='disabled')
        self.add_button.config(state='disabled')
        self.person_box.config(state='disabled')
        self.power_box.config(state='disabled')
        self.tree.delete(*self.tree.get_children())
        threading.Thread(target=self.run, args=(paths, sheet_path, person, power, excel_file, ppt_file, cloud_path), daemon=True).start()

    def run(self, paths, sheet_path=None, person=None, power='', excel_file=None, ppt_file=None, cloud_path=''):
        groups = []
        try:
            info = None
            sheet_result = ''
            if person:
                self.events.put(('status', '正在采集电脑型号、CPU、内存和 C 盘空间……'))
                try:
                    info = workbook.computer_info()
                except (OSError, ValueError, subprocess.SubprocessError) as exc:
                    sheet_result = '电脑信息采集失败，表格未更新：' + str(exc)
            stopped = {}
            for name, path in paths.items():
                if path:
                    self.events.put(('status', '正在结束已有进程：' + name + '……'))
                    stopped[name] = stop_existing(path)
            if cloud_path and not paths.get('浏览器'):
                self.events.put(('status', '正在结束 Edge 已有进程以测试云文档……'))
                stopped['云文档'] = stop_existing(cloud_path)
            for name, path in paths.items():
                if not path:
                    group = {'name': name, 'path': '', 'row': {'status': '未测试', 'note': '未勾选'}, 'tracked': {}}
                    groups.append(group)
                    self.events.put(('row', group))
                    continue
                count, error = stopped[name]
                if error:
                    group = {'name': name, 'path': path, 'row': {'status': '关闭失败', 'note': error}, 'tracked': {}}
                    groups.append(group)
                    self.events.put(('row', group))
                    continue
                self.events.put(('status', '正在启动 ' + name + '……'))
                keyword = ''
                if name == '浏览器':
                    args = '--new-window https://www.baidu.com'
                elif name == 'Excel':
                    target_file = excel_file or str(BASE / 'test.xlsx')
                    args = subprocess.list2cmdline([target_file])
                    keyword = Path(target_file).stem
                elif name == 'PowerPoint':
                    target_file = ppt_file or str(BASE / 'test.pptx')
                    args = subprocess.list2cmdline([target_file])
                    keyword = Path(target_file).stem
                else:
                    args = ''
                trials = []
                for attempt in range(3 if name in ('飞书', 'Excel') else 1):
                    if attempt:
                        self.events.put(('status', f'正在重启 {name}（第 {attempt+1} 次）……'))
                        _, error = stop_existing(path)
                        if error:
                            trials.append({'status': '关闭失败', 'note': error})
                            break
                    row, tracked = engine.measure(path, args, '', 60, keyword, threading.Event())
                    trials.append(dict(row))
                if count:
                    row['note'] = f'启动前结束 {count} 个已有进程；' + row.get('note', '')
                if name == 'Excel':
                    row['note'] += '打开 test.xlsx；'
                if name == 'PowerPoint':
                    row['note'] += '打开 test.pptx；'
                group = {'name': name, 'path': path, 'row': row, 'tracked': tracked}
                groups.append(group)
                if name in ('飞书', 'Excel'):
                    group['trials'] = trials
                    if len(trials) != 3 or any(r['status'] != '成功' for r in trials):
                        row['status'] = '部分完成'
                        row['note'] += '三次启动未全部成功，未计算平均值；'
                if name == '浏览器' and row['status'] == '成功':
                    group['browser_results'] = [dict(row)] + launch_more_browser(path, tracked)
                    if len(group['browser_results']) != 4 or any(r['status'] != '成功' for r in group['browser_results']):
                        row['status'] = '部分完成'
                        row['note'] += '浏览器未成功识别全部 4 个窗口；'
                self.events.put(('row', group))
            if cloud_path:
                self.events.put(('status', '正在打开两份飞书云文档……'))
                browser_group = next((g for g in groups if g['name'] == '浏览器'), None)
                error = stopped.get('浏览器' if paths.get('浏览器') else '云文档', (0, ''))[1]
                stop_failed = bool(error)
                tracked = browser_group['tracked'] if browser_group and paths.get('浏览器') else {}
                reader = None
                doc_results = []
                try:
                    if not error:
                        try:
                            reader = cloud_load.ScreenReader()
                        except (OSError, RuntimeError) as exc:
                            error = str(exc)
                    for name, url in CLOUD_DOCS:
                        if error:
                            doc_results.append((name, {'status': '未测试', 'note': error}))
                            continue
                        self.events.put(('status', f'正在等待{name}内容显示，请保持文档窗口在前台……'))
                        opened = launch_more_browser(cloud_path, tracked, urls=[url])
                        row = opened[0] if opened else {'status': '启动失败'}
                        if row['status'] == '成功':
                            row = cloud_load.wait_for_content(reader, name, row['hwnd'], row['started'])
                        doc_results.append((name, row))
                finally:
                    if reader:
                        reader.close()
                status = ('关闭失败' if stop_failed else '未测试') if error else ('成功' if all(r['status'] == '成功' for _, r in doc_results) else '部分完成')
                shared = bool(browser_group and browser_group['row']['status'] in ('成功', '部分完成'))
                group = {'name': '飞书云文档', 'path': cloud_path, 'tracked': tracked, 'document_results': doc_results,
                         'skip_memory': shared, 'row': {'status': status, 'note': (error or '首页内容显示时间；') + ('内存计入浏览器；' if shared else '') + ''.join(name + '：' + r.get('note', '') for name, r in doc_results if r.get('note'))}}
                groups.append(group)
                self.events.put(('row', group))
            self.events.put(('status', '启动环节结束，等待 5 秒后采集内存……'))
            time.sleep(5)
            sample_time = datetime.now().astimezone().isoformat(timespec='seconds')
            system_memory = psutil.virtual_memory()
            total_ram = sample(groups, system_memory.total)
            output = save_results(groups, total_ram, sample_time, system_memory, person, power)
            saved_person = None
            if person and info is not None:
                self.events.put(('status', '正在将电脑信息写入人员表格……'))
                try:
                    feishu = next((g for g in groups if g['name'] == '飞书'), None)
                    trials = feishu.get('trials', []) if feishu else []
                    average = round(sum(r['elapsed_ms'] for r in trials) / 3000, 3) if len(trials) == 3 and all(r['status'] == '成功' for r in trials) else None
                    excel = next((g for g in groups if g['name'] == 'Excel'), None)
                    excel_trials = excel.get('trials', []) if excel else []
                    excel_average = round(sum(r['elapsed_ms'] for r in excel_trials) / 3000, 3) if len(excel_trials) == 3 and all(r['status'] == '成功' for r in excel_trials) else None
                    cloud = next((g for g in groups if g['name'] == '飞书云文档'), None)
                    documents = dict(cloud.get('document_results', [])) if cloud else {}
                    def doc_time(name):
                        item = documents.get(name, {})
                        return round(item['elapsed_ms'] / 1000, 3) if item.get('status') == '成功' else None
                    ppt = next((g for g in groups if g['name'] == 'PowerPoint'), None)
                    ppt_row = ppt['row'] if ppt else {}
                    ppt_time = round(ppt_row['elapsed_ms'] / 1000, 3) if ppt_row.get('status') == '成功' else None
                    usage = (round((system_memory.total - system_memory.available) / 1024**3, 2), system_memory.percent)
                    number = workbook.write_computer_info(sheet_path, person, info, power, average, excel_average, usage,
                                                          cloud_table=doc_time('终端报表'), cloud_word=doc_time('卡顿分析报告'), ppt_time=ppt_time)
                    saved_person = (person[0], number, person[2], person[3])
                    sheet_result = f'人员表格已更新并回读：{person[2]}，第 {number} 行，{power}；系统内存 {usage[0]:.2f} GiB / {usage[1]:.1f}%。' + (f'飞书平均 {average} 秒；' if average is not None else '飞书平均未填写；') + (f'Excel 平均 {excel_average} 秒。' if excel_average is not None else 'Excel 平均未填写。')
                    if person[0] == '测试样例跟进':
                        sheet_result += ' 云文档多维表格' + (f" {doc_time('终端报表')} 秒；" if doc_time('终端报表') is not None else '未填写；') + 'Word' + (f" {doc_time('卡顿分析报告')} 秒。" if doc_time('卡顿分析报告') is not None else '未填写。')
                except (OSError, ValueError, subprocess.SubprocessError) as exc:
                    sheet_result = '人员表格写入或回读失败：' + str(exc)
            self.events.put(('done', (groups, total_ram, output, system_memory, sheet_result, sheet_path, saved_person)))
        except Exception as exc:
            self.events.put(('error', str(exc)))

    def show_group(self, g):
        row = g['row']
        elapsed = f"{row['elapsed_ms']/1000:.3f}" if row.get('elapsed_ms') is not None else '—'
        if g.get('browser_results'):
            elapsed = ' / '.join(f"{r['elapsed_ms']/1000:.3f}" if r.get('elapsed_ms') is not None else r['status'] for r in g['browser_results'])
        if g.get('document_results'):
            elapsed = ' / '.join(f"{name} {r['elapsed_ms']/1000:.3f}" if r.get('elapsed_ms') is not None else f"{name} {r['status']}" for name, r in g['document_results'])
        if g.get('trials'):
            trials = g['trials']
            elapsed = ' / '.join(f"{r['elapsed_ms']/1000:.3f}" if r.get('elapsed_ms') is not None else r['status'] for r in trials)
            if len(trials) == 3 and all(r['status'] == '成功' for r in trials):
                elapsed += f"；平均 {sum(r['elapsed_ms'] for r in trials)/3000:.3f}"
        self.tree.insert('', 'end', text=g['name'], values=(row['status'], elapsed,
            f"{g['bytes']/1048576:.1f}" if 'bytes' in g else '—',
            f"{g['percent']:.2f}%" if 'percent' in g else '—', row.get('note', '') + g.get('sample_note', '')))

    def poll(self):
        try:
            while True:
                kind, value = self.events.get_nowait()
                if kind == 'paths':
                    for name, path in value.items():
                        self.paths[name].set(path)
                    self.start_button.config(state='normal')
                    self.status.set('请检查路径；浏览器将打开 4 个百度窗口。')
                elif kind == 'status':
                    self.status.set(value)
                elif kind == 'row':
                    self.show_group(value)
                elif kind == 'done':
                    groups, total_ram, output, system_memory, sheet_result, sheet_path, saved_person = value
                    self.tree.delete(*self.tree.get_children())
                    for g in groups:
                        self.show_group(g)
                    amount = sum(g.get('bytes', 0) for g in groups)
                    self.tree.insert('', 'end', text='已采集项目合计', values=('', '', f'{amount/1048576:.1f}', f'{amount/total_ram*100:.2f}%', '工作集相加，可能重复计算共享内存'))
                    self.tree.insert('', 'end', text='系统总内存占用', values=('', '', f'{(system_memory.total-system_memory.available)/1048576:.1f}', f'{system_memory.percent:.1f}%', '整机物理内存，包含系统及其他程序'))
                    self.status.set('采样完成，结果已保存：' + str(output) + '。' + sheet_result + ' 关闭失败、启动失败、超时或权限不足时结果可能不完整。')
                    self.start_button.config(state='normal')
                    self.sheet_button.config(state='normal')
                    self.add_button.config(state='normal')
                    self.person_box.config(state='readonly')
                    self.power_box.config(state='readonly')
                    if saved_person and self.sheet_path.get() == sheet_path:
                        self.load_people(sheet_path, saved_person)
                elif kind == 'error':
                    self.status.set('测试中断：' + value)
                    self.start_button.config(state='normal')
                    self.sheet_button.config(state='normal')
                    self.add_button.config(state='normal')
                    self.person_box.config(state='readonly')
                    self.power_box.config(state='readonly')
        except queue.Empty:
            pass
        self.root.after(100, self.poll)


if __name__ == '__main__':
    root = tk.Tk()
    App(root)
    root.mainloop()
