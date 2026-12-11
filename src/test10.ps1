$ErrorActionPreference = "Continue"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$src = "D:\Проекты (VBA -программы)\Проект Планирование\Планировщик v1.xlsm"
$tmp = "C:\Users\kolco\AppData\Local\Temp\opencode\planning\v1\test10.xlsm"
Copy-Item -LiteralPath $src -Destination $tmp -Force

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$wb = $xl.Workbooks.Open($tmp)
$wsP = $wb.Worksheets.Item("Процессы")
$wsG = $wb.Worksheets.Item("Гант")
$wsR = $wb.Worksheets.Item("График")
$wsH = $wb.Worksheets.Item("Праздники")

try { $xl.Run("RunAll"); Write-Output "run1 OK" } catch { Write-Output ("run1 FAIL: " + $_.Exception.Message) }

# процесс на 10.12 -> сейчас ОК
$wsP.Cells(8, 4).Value2 = [string]"6-АДГ"
$wsP.Cells(8, 5).Value2 = [string]"P-450-2.0"
$wsP.Cells(8, 6).Value2 = [string]"3000"
$wsP.Cells(8, 8).Value2 = [string]"10.12.2026 08:00"
try { $xl.Run("RunAll"); Write-Output "run2 OK" } catch { Write-Output ("run2 FAIL: " + $_.Exception.Message) }
Write-Output ("before holiday: r8 st=" + $wsP.Cells(8,16).Text)
Write-Output ("before holiday: roster 10.12 fill=" + $wsR.Cells(3,12).Interior.Color + " gantt hdr=" + $wsG.Cells(4,220).Interior.Color)

# вводим праздник на лист «Праздники» — без нажатия кнопки
$wsH.Activate()
$lastH = $wsH.Cells($wsH.Rows.Count, 1).End(-4162).Row
$wsH.Cells($lastH + 1, 1).Value2 = [string]"10.12.2026"
$wsH.Cells($lastH + 1, 2).Value2 = [string]"Тестовый праздник"
Start-Sleep -Milliseconds 500

Write-Output ("after holiday: roster 10.12 fill=" + $wsR.Cells(3,12).Interior.Color + " (ждём 14083324)")
Write-Output ("after holiday: gantt hdr 10.12 fill=" + $wsG.Cells(4,220).Interior.Color + " (ждём 14083324)")
Write-Output ("after holiday: r8 st=" + $wsP.Cells(8,16).Text + " msg=[" + $wsP.Cells(8,17).Text + "]")
Write-Output ("after holiday: active sheet=" + $wb.ActiveSheet.Name)

$wb.Close($false)
$xl.Quit()
Write-Output "DONE"
