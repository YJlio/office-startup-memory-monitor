import csv
import ctypes as C
from ctypes import wintypes as W
import os
import platform
import statistics
import subprocess
import threading
import time
from datetime import datetime
import psutil

user32 = C.WinDLL('user32', use_last_error=True)
CALLBACK = C.WINFUNCTYPE(W.BOOL, W.HWND, W.LPARAM)
user32.EnumWindows.argtypes = [CALLBACK, W.LPARAM]
user32.IsWindowVisible.argtypes = [W.HWND]
user32.GetWindowThreadProcessId.argtypes = [W.HWND, C.POINTER(W.DWORD)]
user32.GetWindowTextLengthW.argtypes = [W.HWND]
user32.GetWindowTextW.argtypes = [W.HWND, W.LPWSTR, C.c_int]
user32.GetWindow.argtypes = [W.HWND, W.UINT]
user32.GetWindow.restype = W.HWND
user32.GetWindowLongW.argtypes = [W.HWND, C.c_int]
user32.GetWindowLongW.restype = W.LONG
user32.GetWindowRect.argtypes = [W.HWND, C.POINTER(W.RECT)]
user32.PostMessageW.argtypes = [W.HWND, W.UINT, W.WPARAM, W.LPARAM]

def windows(pids=None, keyword=''):
    found = []
    @CALLBACK
    def visit(hwnd, _):
        pid = W.DWORD()
        user32.GetWindowThreadProcessId(hwnd, C.byref(pid))
        if (pids is None or pid.value in pids) and user32.IsWindowVisible(hwnd):
            # Owned main windows are valid; exclude tool windows rather than all owners.
            if user32.GetWindowLongW(hwnd, -20) & 0x80:
                return True
            rect = W.RECT()
            if not user32.GetWindowRect(hwnd, C.byref(rect)) or rect.right <= rect.left or rect.bottom <= rect.top:
                return True
            buf = C.create_unicode_buffer(user32.GetWindowTextLengthW(hwnd) + 1)
            user32.GetWindowTextW(hwnd, buf, len(buf))
            if keyword.casefold() in buf.value.casefold():
                found.append((hwnd, pid.value, buf.value or '[无标题窗口]'))
        return True
    user32.EnumWindows(visit, 0)
    return found

def normalized(path):
    return os.path.normcase(os.path.realpath(path))

def existing(path):
    target = normalized(path)
    return [p.pid for p in psutil.process_iter(['exe']) if p.info['exe'] and
            (normalized(p.info['exe']) == target or
             (os.path.basename(target) in ('feishu.exe', 'doubao.exe') and related_executable(target, p.info['exe'])))]

WPS_EXECUTABLES = {'wps.exe', 'et.exe', 'wpp.exe', 'wpspdf.exe', 'wpspdfreader.exe',
                   'wpsoffice.exe', 'wpscenter.exe', 'ksolaunch.exe'}

def related_executable(target, candidate):
    target, candidate = normalized(target), normalized(candidate)
    if target == candidate:
        return True
    if os.path.basename(target) == os.path.basename(candidate) and os.path.basename(target) in ('feishu.exe', 'doubao.exe'):
        def install_dir(path):
            folder = os.path.dirname(path)
            return os.path.dirname(folder) if os.path.basename(folder) == 'app' else folder
        return install_dir(target) == install_dir(candidate)
    if os.path.basename(target) not in WPS_EXECUTABLES or os.path.basename(candidate) not in WPS_EXECUTABLES:
        return False
    # shortcut: WPS handoffs must stay in this installation tree; extend only for a verified different layout.
    parts = target.split(os.sep)
    root = os.sep.join(parts[:parts.index('office6')]) if 'office6' in parts else os.path.dirname(target)
    return os.path.commonpath([root, candidate]) == root if os.path.splitdrive(root)[0] == os.path.splitdrive(candidate)[0] else False

def matching_process(pid, path):
    try:
        proc = psutil.Process(pid)
        return proc if proc.is_running() and related_executable(path, proc.exe()) else None
    except (psutil.NoSuchProcess, psutil.AccessDenied, OSError):
        return None

def refresh_tree(tracked):
    for proc in list(tracked.values()):
        try:
            if proc.is_running():
                for child in proc.children(recursive=True):
                    tracked[child.pid] = child
        except (psutil.NoSuchProcess, psutil.AccessDenied):
            pass
    return {pid for pid, p in tracked.items() if p.is_running()}

def measure(path, args, cwd, timeout, keyword, cancel):
    row = dict(time=datetime.now().astimezone().isoformat(timespec='seconds'), path=path,
               args=args, cwd=cwd, keyword=keyword, timeout_s=timeout,
               computer=platform.node(), os=platform.platform(), status='', elapsed_ms=None,
               pid='', title='', note='', auto_close_allowed=True,
               criterion='启动请求至目标进程树或同安装目录WPS进程的新可见窗口（非业务就绪）')
    tracked = {}
    if cancel.is_set():
        row['status'] = '已取消'
        return row, tracked
    try:
        before = {p.pid:p.info['create_time'] for p in psutil.process_iter(['create_time'])}
        existing_tree = {}
        for pid in existing(path):
            try:
                existing_tree[pid] = psutil.Process(pid)
            except psutil.NoSuchProcess:
                pass
        existing_pids = refresh_tree(existing_tree)
        initial = windows()
        for _, pid, title in initial:
            if pid in existing_pids or matching_process(pid, path):
                row.update(status='已运行', pid=pid, title=title, note='目标软件已有可见窗口，请先关闭该窗口后测试。')
                return row, tracked
        initial_handles = {(hwnd, pid) for hwnd, pid, _ in initial}
        command = subprocess.list2cmdline([path]) + (' ' + args if args else '')
        start = time.perf_counter()
        proc = subprocess.Popen(command, cwd=cwd or os.path.dirname(path))
        threading.Thread(target=proc.wait, daemon=True).start()
        row['pid'] = proc.pid
        try:
            tracked[proc.pid] = psutil.Process(proc.pid)
        except psutil.NoSuchProcess:
            pass
        while True:
            if cancel.is_set():
                row['status'] = '已取消'
                break
            pids = refresh_tree(tracked)
            matches = []
            for hwnd, pid, title in windows(keyword=keyword):
                if (hwnd, pid) in initial_handles:
                    continue
                candidate = tracked.get(pid) if pid in pids else matching_process(pid, path)
                if candidate is not None:
                    matches.append((hwnd, pid, title, candidate))
                    break
            elapsed = time.perf_counter() - start
            if elapsed >= timeout:
                visible = [title for _, pid, title in windows() if pid in pids or matching_process(pid, path)]
                note = '规定时间内未识别匹配窗口。'
                if visible:
                    note += '检测到目标窗口：'+ '；'.join(visible[:3])+'。请检查“窗口标题包含”设置。'
                else:
                    note += '请检查EXE路径、权限或启动器是否转交其他安装目录。'
                row.update(status='超时', note=note)
                break
            if matches:
                row.update(status='成功', elapsed_ms=round(elapsed * 1000, 3), pid=matches[0][1], title=matches[0][2], window_handle=matches[0][0])
                candidate = matches[0][3]
                row['window_process_time'] = candidate.create_time()
                row['close_existing_windows'] = [h for h,p in initial_handles if p == candidate.pid]
                if before.get(candidate.pid) == candidate.create_time():
                    row.update(auto_close_allowed=False, note='本轮由已有后台进程创建新窗口；计时含后台复用；仅关闭本轮窗口，保留后台进程。')
                else:
                    tracked[candidate.pid] = candidate
                break
            cancel.wait(0.01)
    except (OSError, psutil.Error) as exc:
        row.update(status='启动失败', note=str(exc))
    return row, tracked

def close_owned(tracked, timeout=15, measured=None, cancel=None):
    # WPS may keep background processes alive after its last window closes.
    shared = measured is not None and not measured.get('auto_close_allowed', True)
    def remaining():
        if shared:
            if 'window_process_time' in measured:
                try:
                    if psutil.Process(measured['pid']).create_time() != measured['window_process_time']:
                        return []
                except psutil.NoSuchProcess:
                    return []
            return [(h,p,t) for h,p,t in windows({measured['pid']})
                    if h == measured['window_handle'] or h not in measured.get('close_existing_windows', [])]
        return windows(refresh_tree(tracked))
    targets = remaining()
    for hwnd, pid, _ in targets:
        if shared and hwnd != measured['window_handle']:
            continue
        if not user32.PostMessageW(hwnd, 0x0010, 0, 0):
            return False
    last_visible = time.perf_counter()
    deadline = last_visible + timeout
    while True:
        now = time.perf_counter()
        if cancel is not None and cancel.is_set():
            return False
        if remaining():
            last_visible = now
        elif now - last_visible >= 0.5:
            return True
        if now >= deadline:
            return False
        if cancel is not None:
            cancel.wait(0.05)
        else:
            time.sleep(0.05)


def summarize(rows):
    values = [r['elapsed_ms'] for r in rows if r['status'] == '成功' and r.get('elapsed_ms') is not None]
    if not values:
        return None
    return dict(count=len(values), mean=statistics.mean(values), median=statistics.median(values), min=min(values), max=max(values))

def export_csv(path, rows):
    keys = ['round','time','status','elapsed_ms','pid','title','path','args','cwd','keyword','timeout_s','criterion','computer','os','note','auto_close_allowed']
    def safe(value):
        if isinstance(value, str) and value.lstrip().startswith(('=', '+', '-', '@')):
            return "'" + value
        return value
    with open(path, 'w', encoding='utf-8-sig', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=keys)
        writer.writeheader()
        for row in rows:
            writer.writerow({k:safe(row.get(k,'')) for k in keys})
