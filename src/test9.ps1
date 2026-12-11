$ErrorActionPreference = "Continue"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$src = "D:\Проекты (VBA -программы)\Проект Планирование\Планировщик v1.xlsm"
$tmp = "C:\Users\kolco\AppData\Local\Temp\opencode\planning\v1\test9.xlsm"
Copy-Item -LiteralPath $src -Destination $tmp -Force

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$wb = $xl.Workbooks.Open($tmp)
$wsP = $wb.Worksheets.Item("Процессы")
$wsG = $wb.Worksheets.Item("Гант")

Write-Output ("ids: r4=" + $wsP.Cells(4,1).Text + " r5=" + $wsP.Cells(5,1).Text + " r6=" + $wsP.Cells(6,1).Text + " r7=" + $wsP.Cells(7,1).Text)

try { $xl.Run("RunAll"); Write-Output "run1 OK" } catch { Write-Output ("run1 FAIL: " + $_.Exception.Message) }
for ($r = 4; $r -le 7; $r++) {
    Write-Output ("r" + $r + " " + $wsP.Cells($r,1).Text + " st=" + $wsP.Cells($r,16).Text + " msg=[" + $wsP.Cells($r,17).Text + "]")
}
Write-Output ("gantt A1=" + $wsG.Cells(1,1).Text)

try { $xl.Run("ClearGantt"); Write-Output "clear OK" } catch { Write-Output ("clear FAIL: " + $_.Exception.Message) }
Write-Output ("after clear: r4 st=[" + $wsP.Cells(4,16).Text + "] gantt A1=[" + $wsG.Cells(1,1).Text + "]")

try { $xl.Run("RunAll"); Write-Output "run2 OK" } catch { Write-Output ("run2 FAIL: " + $_.Exception.Message) }
Write-Output ("after run2: r4 st=" + $wsP.Cells(4,16).Text + " bar r7=[" + $wsG.Cells(7,32).Value2 + "]")

# новая строка без ID -> должна получить 5 при пересчёте (без участия события листа)
$wsP.Cells(8, 4).Value2 = [string]"7-АДГ"
$wsP.Cells(8, 5).Value2 = [string]"P-500-1.4"
$wsP.Cells(8, 6).Value2 = [string]"500"
$wsP.Cells(8, 8).Value2 = [string]"10.12.2026 08:00"
Write-Output ("row8 id before run = [" + $wsP.Cells(8,1).Text + "]")
$wsP.Cells(8, 1).ClearContents()
try { $xl.Run("RunAll"); Write-Output "run3 OK" } catch { Write-Output ("run3 FAIL: " + $_.Exception.Message) }
Write-Output ("row8 id after run = [" + $wsP.Cells(8,1).Text + "] st=" + $wsP.Cells(8,16).Text + " msg=[" + $wsP.Cells(8,17).Text + "]")

$wb.Close($false)
$xl.Quit()
Write-Output "DONE"
