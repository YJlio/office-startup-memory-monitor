[Console]::OutputEncoding=[Text.Encoding]::UTF8
$ErrorActionPreference='Stop'
$data=$env:OFFICE_TEST_WORKBOOK | ConvertFrom-Json
$excel=$null; $book=$null
try {
    $excel=New-Object -ComObject Excel.Application
    $excel.Visible=$false; $excel.DisplayAlerts=$false
    $book=$excel.Workbooks.Open($data.path,0,$false)
    if ($book.ReadOnly) { throw '表格以只读方式打开，请先关闭正在编辑的表格。' }
    $sheet=$book.Worksheets.Item($data.sheet)
    $headers=@{ '2,3'='姓名'; '2,5'='部门'; '2,6'='电脑型号'; '2,7'='CPU'; '2,8'='内存（G）'; '2,9'='C:盘剩余空间（G）'; '3,13'='内存占用'; '3,14'='内存占比'; '3,17'='插电'; '3,22'='不插电'; '4,17'='飞书应用'; '4,18'='云文档多维表格'; '4,19'='云文档Word'; '4,20'='MSExcel'; '4,21'='PPT'; '4,22'='飞书'; '4,23'='云文档多维表格'; '4,24'='云文档Word'; '4,25'='MSExcel'; '4,26'='PPT' }
    foreach ($key in $headers.Keys) {
        $r,$c=$key.Split(',')
        if (([string]$sheet.Cells.Item([int]$r,[int]$c).Value2 -replace '\s','') -cne $headers[$key]) { throw "新版表格第 $r 行第 $c 列表头不匹配，未写入。" }
    }
    $target=[int]$data.row
    if ($target -eq 0) {
        $last=$sheet.UsedRange.Row+$sheet.UsedRange.Rows.Count-1
        for ($r=5; $r -le $last; $r++) {
            if (([string]$sheet.Cells.Item($r,3).Value2).Trim() -ceq $data.name -and ([string]$sheet.Cells.Item($r,5).Value2).Trim() -ceq $data.department) { throw '相同姓名和部门已存在，请重新选择人员。' }
        }
        for ($r=5; $r -le $last; $r++) {
            $sequence=0.0
            if (-not [double]::TryParse([string]$sheet.Cells.Item($r,2).Value2,[ref]$sequence)) { continue }
            $occupied=$false
            foreach ($c in @(3,4,5,6,7,8,9,13,14,17,18,19,20,21,22,23,24,25,26)) {
                if ($null -ne $sheet.Cells.Item($r,$c).Value2) { $occupied=$true; break }
            }
            if (-not $occupied) { $target=$r; break }
        }
        if ($target -eq 0) { throw '新版表格没有可安全使用的空白人员行，请先在表中准备空行。' }
    } elseif (([string]$sheet.Cells.Item($target,3).Value2).Trim() -cne $data.name -or ([string]$sheet.Cells.Item($target,5).Value2).Trim() -cne $data.department) {
        throw '人员或部门已改变，请重新选择表格和姓名。'
    }
    if ($data.power -eq '插电') { $cols=@(17,18,19,20,21) } elseif ($data.power -eq '不插电') { $cols=@(22,23,24,25,26) } else { throw '请选择用电状态。' }
    $writeColumns=@(6,7,8,9,13,14)+$cols
    if ([int]$data.row -eq 0) { $writeColumns+=@(3,5) }
    foreach ($c in $writeColumns) { if ($sheet.Cells.Item($target,$c).MergeCells) { throw "目标第 $target 行第 $c 列为合并单元格，未写入。" } }
    if ([int]$data.row -eq 0) { $sheet.Cells.Item($target,3).Value2=$data.name; if ($data.department) { $sheet.Cells.Item($target,5).Value2=$data.department } }
    $sheet.Cells.Item($target,6).Value2=[string]$data.values[0]
    $sheet.Cells.Item($target,7).Value2=[string]$data.values[1]
    $sheet.Cells.Item($target,8).Value2=[double]$data.values[2]
    $sheet.Cells.Item($target,9).Value2=[double]$data.disk_gb
    if ($null -ne $data.system_usage) {
        $sheet.Cells.Item($target,13).Value2=[double]$data.system_usage[0]
        $sheet.Cells.Item($target,13).NumberFormat='0.00'
        $sheet.Cells.Item($target,14).Value2=[double]($data.system_usage[1]/100)
        $sheet.Cells.Item($target,14).NumberFormat='0.0%'
    }
    $times=@($data.average,$data.cloud_table,$data.cloud_word,$data.excel_average,$data.ppt_time)
    for ($i=0; $i -lt $times.Count; $i++) { if ($null -ne $times[$i]) { $sheet.Cells.Item($target,$cols[$i]).Value2=[double]$times[$i] } }
    $book.Save()
    Write-Output $target
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit() }
}
