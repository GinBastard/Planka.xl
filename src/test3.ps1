$ErrorActionPreference = "Continue"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$src = "D:\Проекты (VBA -программы)\Проект Планирование\Планировщик v1.xlsm"
$tmp = "C:\Users\kolco\AppData\Local\Temp\opencode\planning\v1\test3.xlsm"
Copy-Item -LiteralPath $src -Destination $tmp -Force

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$wb = $xl.Workbooks.Open($tmp)
$wsP = $wb.Worksheets.Item("Процессы")
$wsG = $wb.Worksheets.Item("Гант")
$wsR = $wb.Worksheets.Item("График")

# конфликт: P5 на 6-АДГ 01.12 10:00 пересекает P1
$wsP.Cells(8,1).Value2 = [string]"P5"
$wsP.Cells(8,4).Value2 = [string]"6-АДГ"
$wsP.Cells(8,5).Value2 = [string]"P-450-2.0"
$wsP.Cells(8,6).Value2 = [string]"5000"
$wsP.Cells(8,8).Value2 = [string]"01.12.2026 10:00"

try { $xl.Run("RunAll"); Write-Output "run1 OK" } catch { Write-Output ("run1 FAIL: " + $_.Exception.Message) }
for ($r = 4; $r -le 8; $r++) {
    Write-Output ("r" + $r + " " + $wsP.Cells($r,1).Text + " st=" + $wsP.Cells($r,16).Text + " | " + $wsP.Cells($r,17).Text)
}
Write-Output ("bar r7 = [" + $wsG.Cells(7,12).Text + "]")
Write-Output ("bar r8 = [" + $wsG.Cells(8,12).Text + "]  (второй процесс на той же линии)")

try { $xl.Run("RunAll"); Write-Output "run2 OK" } catch { Write-Output ("run2 FAIL: " + $_.Exception.Message) }
Write-Output ("after run2 bar r7 = [" + $wsG.Cells(7,12).Text + "]")

Write-Output ("gantt hdr: D4=" + $wsG.Cells(4,4).Text + " AX4=" + $wsG.Cells(4,50).Text)
Write-Output ("roster hdr C3=" + $wsR.Cells(3,3).Text + " D3=" + $wsR.Cells(3,4).Text + " E3=" + $wsR.Cells(3,5).Text)
Write-Output ("roster row2: C2=" + $wsR.Cells(2,3).Text + " D2=" + $wsR.Cells(2,4).Text + " E2=" + $wsR.Cells(2,5).Text + " F2=" + $wsR.Cells(2,6).Text)

# weekend clear -> pale orange (7 декабря = понедельник, 5 декабря = суббота)
$wsR.Activate()
$wsR.Range("G4:H4").Select()
$xl.Run("ClearSel")
Write-Output ("roster G4 fill=" + $wsR.Cells(4,7).Interior.Color + " H4 fill=" + $wsR.Cells(4,8).Interior.Color + " (сб, вс)")

$wb.Close($false)
$xl.Quit()
Write-Output "DONE"
