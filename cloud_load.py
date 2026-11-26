import base64
import json
import queue
import re
import subprocess
import sys
import threading
import time
from pathlib import Path


def content_visible(name, observation):
    if not observation.get('visible'):
        return False
    lines = [(re.sub(r'[\s：:]+', '', line.get('text', '')), line.get('y', 0)) for line in observation.get('lines', [])]
    text = ''.join(line for line, _ in lines)
    if any(word in text for word in ('加载中', '计算中', '正在加载')):
        return False
    if name == '卡顿分析报告':
        return '办公电脑卡顿问题分析报告' in text and '问题概述' in text and '问题办公电脑卡顿' in text
    if name == '终端报表':
        header = next((y for line, y in lines if '设备名称' in line), None)
        return header is not None and ('登录用户' in text or '用户ID' in text) and any(header + 10 < y < observation.get('height', 0) * .85 and len(re.findall(r'\d', line)) >= 3 for line, y in lines)
    return False


class ScreenReader:
    def __init__(self):
        script = (Path(getattr(sys, '_MEIPASS', Path(__file__).resolve().parent)) / 'cloud_ocr.ps1').read_text(encoding='utf-8')
        command = base64.b64encode(script.encode('utf-16le')).decode('ascii')
        self.proc = subprocess.Popen(['powershell.exe', '-NoProfile', '-NonInteractive', '-EncodedCommand', command],
                                     stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL,
                                     encoding='utf-8', creationflags=subprocess.CREATE_NO_WINDOW)
        self.output = queue.Queue()
        threading.Thread(target=self._read, daemon=True).start()
        try:
            ready = self.output.get(timeout=15)
        except queue.Empty:
            self.close()
            raise RuntimeError('系统文字识别初始化超时')
        if ready != 'READY':
            self.close()
            raise RuntimeError('系统中文文字识别不可用')

    def _read(self):
        for line in self.proc.stdout:
            self.output.put(line.strip())

    def read(self, hwnd, timeout):
        self.proc.stdin.write(str(hwnd) + '\n')
        self.proc.stdin.flush()
        try:
            return json.loads(self.output.get(timeout=timeout))
        except (queue.Empty, ValueError) as exc:
            raise RuntimeError('页面内容识别失败或超时') from exc

    def close(self):
        if self.proc.poll() is None:
            self.proc.terminate()
        self.proc.wait(timeout=5)


def wait_for_content(reader, name, hwnd, started, timeout=120):
    deadline = started + timeout
    first = None
    while time.perf_counter() < deadline:
        try:
            observation = reader.read(hwnd, max(.1, min(5, deadline - time.perf_counter())))
        except (RuntimeError, OSError, BrokenPipeError):
            return {'status': '识别失败', 'note': '无法识别页面，请检查系统文字识别功能。'}
        if observation.get('error'):
            return {'status': '识别失败', 'note': '无法读取文档窗口画面。'}
        if observation.get('captured', 0) >= started and content_visible(name, observation):
            if first is not None and observation['captured'] > first:
                return {'status': '成功', 'elapsed_ms': (first - started) * 1000}
            first = observation['captured']
        else:
            first = None
        time.sleep(.2)
    return {'status': '超时', 'note': '未确认正文或表格数据已显示，请检查登录、权限和页面是否位于前台。'}
