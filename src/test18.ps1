$ErrorActionPreference = "Continue"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$src = "D:\Проекты (VBA -программы)\Проект Планирование\Планировщик v1.xlsm"
$tmp = "C:\Users\kolco\AppData\Local\Temp\opencode\planning\v1\test18.xlsm"
Copy-Item -LiteralPath $src -Destination $tmp -Force

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$xl.AutomationSecurity = 1
$wb = $xl.Workbooks.Open($tmp)
$wsP = $wb.Worksheets.Item("Процессы")
$wsG = $wb.Worksheets.Item("Гант")
$wsR = $wb.Worksheets.Item("График")
$wsN = $wb.Worksheets.Item("Настройки")

try { $xl.Run("RunAll"); Write-Output "run OK" } catch { Write-Output ("run FAIL: " + $_.Exception.Message) }

# 1) цвет полосы = палитра; меняем L4 -> полоса перекрашивается сама
$idx1 = $wsP.Cells(4,12).Value2
$pal1 = $wsN.Cells(2 + $idx1, 4).Interior.Color
$cnt1 = 0
for ($c = 4; $c -le 900; $c++) { if ($wsG.Cells(7,$c).Interior.Color -eq $pal1) { $cnt1++ } }
Write-Output ("bar color matches palette for L4=" + $idx1 + " -> cells=" + $cnt1)

$wsP.Cells(4,12).Value2 = 1
$pal1b = $wsN.Cells(3,4).Interior.Color
$cnt2 = 0
for ($c = 4; $c -le 900; $c++) { if ($wsG.Cells(7,$c).Interior.Color -eq $pal1b) { $cnt2++ } }
Write-Output ("after L4=1: fill=" + $wsP.Cells(4,12).Interior.Color + " bar cells=" + $cnt2 + " (palette3=" + $pal1b + ")")

# 2) будний день: 07.12.2026 — это колонка 9
$wsR.Cells(4,9).Value2 = "В"
Write-Output ("В в понедельник (кол.9): " + $wsR.Cells(4,9).Interior.Color + " (ждём 15921906)")
$wsR.Cells(4,9).Value2 = "Д"
Write-Output ("вернули Д: " + $wsR.Cells(4,9).Interior.Color)

# 3) суббота 12.12 — колонка 14
$wsR.Cells(4,14).Value2 = "Б"
Write-Output ("Б в субботу: " + $wsR.Cells(4,14).Interior.Color + " (ждём 14083324)")
$wsR.Cells(4,14).Value2 = "В"
Write-Output ("В в субботу: " + $wsR.Cells(4,14).Interior.Color + " (ждём 14083324)")
$wsR.Cells(4,14).Value2 = "Д"
Write-Output ("вернули Д: " + $wsR.Cells(4,14).Interior.Color)

# 4) «Обновить и пересчитать» на Графике
$wsP.Cells(4,17).Value2 = "старое сообщение"
$wsR.Cells(4,9).Value2 = "Д"
try { $xl.Run("UpdateRosterAndRun"); Write-Output "update+run OK" } catch { Write-Output ("update+run FAIL: " + $_.Exception.Message) }
Write-Output ("proc1 status=[" + $wsP.Cells(4,16).Text + "] msg=[" + $wsP.Cells(4,17).Text + "]")
Write-Output ("gantt title=" + $wsG.Cells(1,4).Text)

$wb.Close($false)
$xl.Quit()
Write-Output "DONE"
