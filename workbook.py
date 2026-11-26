import json
import base64
import os
import shutil
import subprocess
import sys
from pathlib import Path

from openpyxl import load_workbook

HEADERS = ('姓名', '部门', '电脑型号', 'CPU', '内存', 'C盘剩余空间')


def people(path):
    book = load_workbook(path, read_only=True, data_only=False)
    try:
        if '测试样例跟进' in book.sheetnames:
            sheet = book['测试样例跟进']
            sheet.reset_dimensions()
            if tuple(sheet.cell(2, c).value for c in (3, 5, 6, 7)) != ('姓名', '部门', '电脑型号', 'CPU'):
                raise ValueError('新版表格人员信息表头不匹配，请检查。')
            records = []
            for number, row in enumerate(sheet.iter_rows(min_row=5, values_only=True), 5):
                if len(row) >= 5 and isinstance(row[1], (int, float)) and row[2] and str(row[2]).strip():
                    records.append((sheet.title, number, str(row[2]).strip(), str(row[4] or '').strip()))
            return sheet.title, records
        sheet = book.active
        sheet.reset_dimensions()
        headers = tuple(sheet.cell(1, column).value for column in range(2, 8))
        if headers != HEADERS:
            raise ValueError('表格前六列标题与原表不一致，无法安全匹配字段。')
        return sheet.title, [(sheet.title, row, str(name).strip(), str(department or '').strip())
                             for row, (name, department) in enumerate(sheet.iter_rows(min_row=3, min_col=2, max_col=3, values_only=True), 3)
                             if name and str(name).strip()]
    finally:
        book.close()


def computer_info():
    script = r'''[Console]::OutputEncoding=[Text.Encoding]::UTF8
$ErrorActionPreference='Stop'
$computer=Get-CimInstance Win32_ComputerSystem
$cpu=@(Get-CimInstance Win32_Processor | ForEach-Object { $_.Name.Trim() }) -join ' / '
$memory=(@(Get-CimInstance Win32_PhysicalMemory | Measure-Object -Property Capacity -Sum)[0].Sum)
@{model=$computer.Model;cpu=$cpu;memory=$memory} | ConvertTo-Json -Compress'''
    result = subprocess.run(['powershell.exe', '-NoProfile', '-NonInteractive', '-Command', script],
                            capture_output=True, encoding='utf-8', timeout=30,
                            creationflags=subprocess.CREATE_NO_WINDOW, check=True)
    data = json.loads(result.stdout.lstrip('\ufeff'))
    if not data.get('model') or not data.get('cpu') or not data.get('memory'):
        raise ValueError('未能完整获取电脑型号、CPU 或已安装内存，未写入表格。')
    free = shutil.disk_usage('C:' + os.sep).free
    return [data['model'].strip(), data['cpu'].strip(), round(int(data['memory']) / 1024**3, 2), f'{free / 1024**3:.2f}G']


def write_computer_info(path, person, values, power='', feishu_average=None, excel_average=None, system_usage=None,
                        cloud_table=None, cloud_word=None, ppt_time=None):
    sheet, row, name, department = person
    if any(isinstance(value, str) and value.lstrip().startswith(('=', '+', '-', '@'))
           for value in (name, department, *values)):
        raise ValueError('姓名、部门或电脑信息包含无法安全写入表格的开头字符。')
    if any(value is not None for value in (feishu_average, excel_average, cloud_table, cloud_word, ppt_time)) and power not in ('插电', '不插电'):
        raise ValueError('写入启动平均时间时必须选择插电或不插电。')
    if system_usage is not None and (system_usage[0] < 0 or not 0 <= system_usage[1] <= 100):
        raise ValueError('系统内存采样值无效，未写入表格。')
    if sheet == '测试样例跟进':
        return write_new_workbook(path, person, values, power, feishu_average, excel_average, system_usage, cloud_table, cloud_word, ppt_time)
    payload = json.dumps({'path': os.path.abspath(path), 'sheet': sheet, 'row': row,
                          'name': name, 'department': department, 'values': values,
                          'power': power, 'average': feishu_average, 'excel_average': excel_average,
                          'system_usage': system_usage}, ensure_ascii=False)
    env = dict(os.environ, OFFICE_TEST_WORKBOOK=payload)
    script = r'''[Console]::OutputEncoding=[Text.Encoding]::UTF8
$ErrorActionPreference='Stop'
$data=$env:OFFICE_TEST_WORKBOOK | ConvertFrom-Json
$excel=$null; $book=$null
try {
    $excel=New-Object -ComObject Excel.Application
    $excel.Visible=$false; $excel.DisplayAlerts=$false
    $book=$excel.Workbooks.Open($data.path, 0, $false)
    if ($book.ReadOnly) { throw '表格以只读方式打开，请先关闭其他程序中打开的表格。' }
    $sheet=$book.Worksheets.Item($data.sheet)
    $headers=@('姓名','部门','电脑型号','CPU','内存','C盘剩余空间')
    for ($i=0; $i -lt 6; $i++) {
        if ([string]$sheet.Cells.Item(1, $i+2).Value2 -ne $headers[$i]) { throw '表头已改变，请重新选择表格。' }
    }
    if ($null -ne $data.system_usage -and
        (([string]$sheet.Cells.Item(1,10).Value2 -ne '内存占用') -or
         ([string]$sheet.Cells.Item(1,11).Value2 -ne '内存占比'))) {
        throw '内存占用或内存占比表头已改变，请检查表格。'
    }
    if ($null -ne $data.average) {
        if (([string]$sheet.Cells.Item(1,13).Value2 -replace '\s','') -ne '响应时间插电' -or
            ([string]$sheet.Cells.Item(1,14).Value2 -replace '\s','') -ne '响应时间不插电') {
            throw '响应时间列的表头已改变，请检查表格。'
        }
    }
    $target=[int]$data.row
    if ($target -eq 0) {
        $last=$sheet.UsedRange.Row + $sheet.UsedRange.Rows.Count - 1
        $number=0
        for ($r=3; $r -le $last; $r++) {
            if (([string]$sheet.Cells.Item($r,2).Value2).Trim() -ceq $data.name -and
                ([string]$sheet.Cells.Item($r,3).Value2).Trim() -ceq $data.department) {
                throw '相同姓名和部门已存在，请重新选择人员。'
            }
            $n=0.0
            if ([double]::TryParse([string]$sheet.Cells.Item($r,1).Value2, [ref]$n) -and $n -gt $number) { $number=$n }
        }
        $target=[Math]::Max($last+1, 3)
        $sheet.Cells.Item($target,1).Value2=[double]($number+1)
        $sheet.Cells.Item($target,2).Value2=$data.name
        if ($data.department) { $sheet.Cells.Item($target,3).Value2=$data.department }
    } elseif (([string]$sheet.Cells.Item($target,2).Value2).Trim() -cne $data.name -or
              ([string]$sheet.Cells.Item($target,3).Value2).Trim() -cne $data.department) {
        throw '人员或部门已改变，请重新选择表格和姓名。'
    }
    $headersToAdd=@('飞书平均启动_插电(秒)','飞书平均启动_不插电(秒)','Excel平均启动_插电(秒)','Excel平均启动_不插电(秒)')
    $columns=@{}
    if ($null -ne $data.average -or $null -ne $data.excel_average) {
        $lastColumn=$sheet.UsedRange.Column + $sheet.UsedRange.Columns.Count - 1
        for ($c=1; $c -le $lastColumn; $c++) {
            $title=[string]$sheet.Cells.Item(1,$c).Value2
            if ($title -in $headersToAdd) {
                if ($columns.ContainsKey($title)) { throw '平均启动时间列存在重复表头，请检查表格。' }
                $columns[$title]=$c
            }
        }
        foreach ($title in $headersToAdd) {
            if (-not $columns.ContainsKey($title)) {
                $lastColumn++
                $sheet.Cells.Item(1,$lastColumn).Value2=$title
                $sheet.Columns.Item($lastColumn).ColumnWidth=24
                $columns[$title]=$lastColumn
            }
        }
    }
    for ($i=0; $i -lt 4; $i++) {
        if ($i -eq 2) { $sheet.Cells.Item($target, $i+4).Value2=[double]$data.values[$i] }
        else { $sheet.Cells.Item($target, $i+4).Value2=[string]$data.values[$i] }
    }
    if ($null -ne $data.system_usage) {
        $sheet.Cells.Item($target,10).Value2=[double]$data.system_usage[0]
        $sheet.Cells.Item($target,10).NumberFormat='0.00'
        $sheet.Cells.Item($target,11).Value2=[double]($data.system_usage[1]/100)
        $sheet.Cells.Item($target,11).NumberFormat='0.0%'
    }
    if ($null -ne $data.average) {
        $column=if ($data.power -eq '插电') { 13 } elseif ($data.power -eq '不插电') { 14 } else { throw '未选择用电状态。' }
        $sheet.Cells.Item($target, $column).Value2=[double]$data.average
        $sheet.Cells.Item($target, $columns["飞书平均启动_$($data.power)(秒)"]).Value2=[double]$data.average
    }
    if ($null -ne $data.excel_average) {
        $sheet.Cells.Item($target, $columns["Excel平均启动_$($data.power)(秒)"]).Value2=[double]$data.excel_average
    }
    $book.Save()
    Write-Output $target
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit() }
}'''
    result = subprocess.run(['powershell.exe', '-NoProfile', '-NonInteractive', '-Command', script],
                            env=env, capture_output=True, encoding='utf-8', timeout=60,
                            creationflags=subprocess.CREATE_NO_WINDOW)
    if result.returncode:
        raise OSError(result.stderr.strip() or 'Excel 未能保存表格。')
    row = int(result.stdout.strip())
    book = load_workbook(path, read_only=True, data_only=False)
    try:
        saved = [book[sheet].cell(row, col).value for col in range(4, 8)]
        if saved != values or book[sheet].cell(row, 2).value != name or (book[sheet].cell(row, 3).value or '') != department:
            raise OSError('表格保存后回读不一致，请检查该人员的四个字段。')
        if system_usage is not None and (book[sheet].cell(row, 10).value != system_usage[0] or
                                         abs(book[sheet].cell(row, 11).value - system_usage[1] / 100) > 1e-9):
            raise OSError('系统内存占用保存后回读不一致，请检查内存占用及内存占比列。')
        if feishu_average is not None and book[sheet].cell(row, 13 if power == '插电' else 14).value != feishu_average:
            raise OSError('飞书平均时间保存后回读不一致，请检查对应的响应时间列。')
        headers = {cell.value: cell.column for cell in next(book[sheet].iter_rows(min_row=1, max_row=1)) if cell.value}
        for label, average in (('飞书', feishu_average), ('Excel', excel_average)):
            if average is not None and book[sheet].cell(row, headers[f'{label}平均启动_{power}(秒)']).value != average:
                raise OSError(f'{label} 平均启动时间保存后回读不一致，请检查表格。')
    finally:
        book.close()
    return row


def write_new_workbook(path, person, values, power, feishu_average, excel_average, system_usage, cloud_table, cloud_word, ppt_time):
    sheet, row, name, department = person
    try:
        disk_gb = float(str(values[3]).strip().removesuffix('G'))
    except ValueError as exc:
        raise ValueError('C 盘剩余空间无法转换为 GB 数值，未写入表格。') from exc
    payload = {'path': os.path.abspath(path), 'sheet': sheet, 'row': row, 'name': name, 'department': department,
               'values': values, 'power': power, 'disk_gb': disk_gb, 'average': feishu_average,
               'excel_average': excel_average, 'system_usage': system_usage, 'cloud_table': cloud_table,
               'cloud_word': cloud_word, 'ppt_time': ppt_time}
    env = dict(os.environ, OFFICE_TEST_WORKBOOK=json.dumps(payload, ensure_ascii=False))
    script_path = Path(getattr(sys, '_MEIPASS', Path(__file__).resolve().parent)) / 'workbook_new.ps1'
    script = base64.b64encode(script_path.read_text(encoding='utf-8').encode('utf-16le')).decode('ascii')
    result = subprocess.run(['powershell.exe', '-NoProfile', '-NonInteractive', '-EncodedCommand', script],
                            env=env, capture_output=True, encoding='utf-8', timeout=60,
                            creationflags=subprocess.CREATE_NO_WINDOW)
    if result.returncode:
        raise OSError(result.stderr.strip() or 'Excel 未能保存新版表格。')
    target = int(result.stdout.strip())
    book = load_workbook(path, read_only=True, data_only=False)
    try:
        page = book[sheet]
        expected = {3: name, 5: department or None, 6: values[0], 7: values[1], 8: values[2], 9: disk_gb}
        if system_usage is not None:
            expected.update({13: system_usage[0], 14: system_usage[1] / 100})
        first = 17 if power == '插电' else 22
        for offset, value in enumerate((feishu_average, cloud_table, cloud_word, excel_average, ppt_time)):
            if value is not None:
                expected[first + offset] = value
        for col, value in expected.items():
            actual = page.cell(target, col).value
            if col in (3, 5):
                actual = str(actual or '').strip() or None
            if isinstance(value, (int, float)) and isinstance(actual, (int, float)):
                if abs(actual - value) < 1e-8:
                    continue
            if actual != value:
                raise OSError(f'新版表格保存后回读不一致：第 {target} 行第 {col} 列。')
    finally:
        book.close()
    return target
