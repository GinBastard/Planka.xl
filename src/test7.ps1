$ErrorActionPreference = "Continue"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$src = "D:\Проекты (VBA -программы)\Проект Планирование\Планировщик v1.xlsm"
$tmp = "C:\Users\kolco\AppData\Local\Temp\opencode\planning\v1\test7.xlsm"
Copy-Item -LiteralPath $src -Destination $tmp -Force

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$wb = $xl.Workbooks.Open($tmp)
$wsP = $wb.Worksheets.Item("Процессы")
$wsG = $wb.Worksheets.Item("Гант")
$wsR = $wb.Worksheets.Item("График")
$wsH = $wb.Worksheets.Item("Праздники")
$wsE = $wb.Worksheets.Item("Сотрудники")

$wsR.Cells(4, 7).Value2 = [string]"Д"
$wsE.Cells(13, 1).Value2 = [string]"E9"
$wsE.Cells(13, 2).Value2 = [string]"Тестов Т.Т."
$wsE.Cells(13, 4).Value2 = [string]"Да"
$lastH = $wsH.Cells($wsH.Rows.Count, 1).End(-4162).Row
$wsH.Cells($lastH + 1, 1).Value2 = [string]"10.12.2026"
$wsH.Cells($lastH + 1, 2).Value2 = [string]"Тестовый праздник"

$wsP.Cells(8, 4).Value2 = [string]"6-АДГ"
$wsP.Cells(8, 5).Value2 = [string]"P-450-2.0"
$wsP.Cells(8, 6).Value2 = [string]"12000"
$wsP.Cells(8, 8).Value2 = [string]"04.12.2026 22:00"

try { $xl.Run("RunAll"); Write-Output "RunAll OK" } catch { Write-Output ("RunAll FAIL: " + $_.Exception.Message) }

Write-Output ("r8 st=" + $wsP.Cells(8,16).Text + " msg=" + $wsP.Cells(8,17).Text)
Write-Output ("bar r7 value2=[" + $wsG.Cells(7,98).Value2 + "] font=" + $wsG.Cells(7,98).Font.Color + " bold=" + $wsG.Cells(7,98).Font.Bold)

for ($r = 11; $r -le 13; $r++) {
    Write-Output ("roster r" + $r + " A=[" + $wsR.Cells($r,1).Value2 + "] B=[" + $wsR.Cells($r,2).Value2 + "]")
}

# очистим все смены на 06.12 (колонка 8) -> в Ганте это время должно стать оранжевым
for ($r = 4; $r -le 11; $r++) { $wsR.Cells($r, 8).ClearContents() }
try { $xl.Run("RunAll"); Write-Output "run2 OK" } catch { Write-Output ("run2 FAIL: " + $_.Exception.Message) }
Write-Output ("gantt 06.12 10:00 fill=" + $wsG.Cells(7,134).Interior.Color + " (ждём 14083324 FCE4D6)")
Write-Output ("gantt 06.12 hdr fill=" + $wsG.Cells(4,124).Interior.Color)

$wb.Save()
$wb.Close($false)
$xl.Quit()
Write-Output "DONE"
