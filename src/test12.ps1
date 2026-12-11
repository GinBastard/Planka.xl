$ErrorActionPreference = "Continue"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$src = "D:\Проекты (VBA -программы)\Проект Планирование\Планировщик v1.xlsm"
$tmp = "C:\Users\kolco\AppData\Local\Temp\opencode\planning\v1\test12.xlsm"
Copy-Item -LiteralPath $src -Destination $tmp -Force

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$wb = $xl.Workbooks.Open($tmp)
$wsP = $wb.Worksheets.Item("Процессы")
$wsG = $wb.Worksheets.Item("Гант")
$wsR = $wb.Worksheets.Item("График")

Write-Output "step1: scenario 2500 m at 11.12 12:00"
$wsP.Cells(5, 1).Value2 = 5
$wsP.Cells(5, 2).Value2 = "1005"
$wsP.Cells(5, 3).Value2 = "ООО Тест"
$wsP.Cells(5, 4).Value2 = "6-АДГ"
$wsP.Cells(5, 5).Value2 = "P-450-2.0"
$wsP.Cells(5, 6).Value2 = 2500
$wsP.Cells(5, 7).Value2 = "м"
$dt = New-Object DateTime 2026, 12, 11, 12, 0, 0
$wsP.Cells(5, 8).Value2 = $dt.ToOADate()
try { $xl.Run("RunAll"); Write-Output "run1 OK" } catch { Write-Output ("run1 FAIL: " + $_.Exception.Message) }
Write-Output ("proc5 status=[" + $wsP.Cells(5,16).Text + "] msg=[" + $wsP.Cells(5,17).Text + "]")
Write-Output ("proc5 wrap=" + $wsP.Cells(5,17).WrapText + " rowH=" + $wsP.Rows(5).RowHeight)

Write-Output "step2: buttons on Gantt"
$n = $wsG.Buttons().Count
for ($i = 1; $i -le $n; $i++) {
    $b = $wsG.Buttons($i)
    Write-Output ("btn " + $i + " [" + $b.Caption + "] left=" + $b.Left + " top=" + $b.Top)
}
Write-Output ("freeze=" + $wb.Windows(1).FreezePanes)

Write-Output "step3: day off without people"
$lastEmp = $wsR.Cells($wsR.Rows.Count, 2).End(-4162).Row
Write-Output ("lastEmp row=" + $lastEmp)
for ($r = 4; $r -le $lastEmp; $r++) { $wsR.Cells($r, 22).Value2 = "" }
Write-Output "roster 20.12 cleared"
$wsP.Cells(6, 1).Value2 = 6
$wsP.Cells(6, 2).Value2 = "1006"
$wsP.Cells(6, 3).Value2 = "ООО Тест"
$wsP.Cells(6, 4).Value2 = "6-АДГ"
$wsP.Cells(6, 5).Value2 = "P-450-2.0"
$wsP.Cells(6, 6).Value2 = 1200
$wsP.Cells(6, 7).Value2 = "м"
$d3 = New-Object DateTime 2026, 12, 20, 8, 0, 0
$wsP.Cells(6, 8).Value2 = $d3.ToOADate()
Write-Output "proc6 filled, running"
try { $xl.Run("RunAll"); Write-Output "run2 OK" } catch { Write-Output ("run2 FAIL: " + $_.Exception.Message) }
Write-Output ("proc6 status=[" + $wsP.Cells(6,16).Text + "]")
Write-Output ("proc6 msg=[" + $wsP.Cells(6,17).Text + "]")
Write-Output ("proc6 rowH=" + $wsP.Rows(6).RowHeight)

$wb.Close($false)
$xl.Quit()
Write-Output "DONE"
