$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$workbook = $excel.Workbooks.Open('C:\projects\Tutor-Tracker\SalarySheet.xlsx')
$ws = $workbook.Worksheets.Item(1)

Write-Host "=== Column A (Attendance) ==="
$row = 2
while ($true) {
    $val = $ws.Cells.Item($row, 1).Text
    if ([string]::IsNullOrWhiteSpace($val)) { break }
    Write-Host "Row $row`: $val"
    $row++
}

Write-Host "`n=== Column B (Dates) ==="
$row = 2
while ($true) {
    $val = $ws.Cells.Item($row, 2).Text
    if ([string]::IsNullOrWhiteSpace($val)) { break }
    Write-Host "Row $row`: $val"
    $row++
}

Write-Host "`n=== Column C (Overdue Bucket) ==="
$row = 2
while ($true) {
    $val = $ws.Cells.Item($row, 3).Text
    if ([string]::IsNullOrWhiteSpace($val)) { break }
    Write-Host "Row $row`: $val"
    $row++
}

$excel.CalculateFull()
Write-Host "`nD2 (Total Sessions):" $ws.Range('D2').Value2
Write-Host "E2 (Total Overdue):" $ws.Range('E2').Value2

$workbook.Close($false)
$excel.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($ws) | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook) | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
[GC]::Collect()
[GC]::WaitForPendingFinalizers()
