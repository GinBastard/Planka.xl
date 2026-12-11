$ErrorActionPreference = "Continue"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$src = "D:\Проекты (VBA -программы)\Проект Планирование\Планировщик v1.xlsm"
$tmp = "C:\Users\kolco\AppData\Local\Temp\opencode\planning\v1\test5.xlsm"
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
$wsS = $wb.Worksheets.Item("Сводка")

# 1) Иванову дневная смена на 05.12 (сб): колонка 3 + (5-1) = 7
$wsR.Cells(4, 7).Value2 = [string]"Д"

# 2) новый сотрудник
$wsE.Cells(13, 1).Value2 = [string]"E9"
$wsE.Cells(13, 2).Value2 = [string]"Тестов Т.Т."
$wsE.Cells(13, 4).Value2 = [string]"Да"

# 3) новый праздник 10.12.2026
$lastH = $wsH.Cells($wsH.Rows.Count, 1).End(-4162).Row
$wsH.Cells($lastH + 1, 1).Value2 = [string]"10.12.2026"
$wsH.Cells($lastH + 1, 2).Value2 = [string]"Тестовый праздник"

# 4) процесс 12000 м с 04.12 22:00 (пятница) -> должен залезть на субботу
$wsP.Cells(8, 4).Value2 = [string]"6-АДГ"
$wsP.Cells(8, 5).Value2 = [string]"P-450-2.0"
$wsP.Cells(8, 6).Value2 = [string]"12000"
$wsP.Cells(8, 8).Value2 = [string]"04.12.2026 22:00"
Write-Output ("auto id r8 = [" + $wsP.Cells(8, 1).Text + "]")

# 5) второй новый процесс -> id 6
$wsP.Cells(9, 4).Value2 = [string]"7-АДГ"
$wsP.Cells(9, 5).Value2 = [string]"P-500-1.4"
$wsP.Cells(9, 6).Value2 = [string]"1000"
$wsP.Cells(9, 8).Value2 = [string]"08.12.2026 08:00"
Write-Output ("auto id r9 = [" + $wsP.Cells(9, 1).Text + "]")

try { $xl.Run("RunAll"); Write-Output "RunAll OK" } catch { Write-Output ("RunAll FAIL: " + $_.Exception.Message) }

Write-Output ("r8 id=" + $wsP.Cells(8,1).Text + " dur=" + $wsP.Cells(8,14).Text + " end=" + $wsP.Cells(8,15).Text + " st=" + $wsP.Cells(8,16).Text)
Write-Output ("r8 msg=" + $wsP.Cells(8,17).Text)
Write-Output ("r9 id=" + $wsP.Cells(9,1).Text + " st=" + $wsP.Cells(9,16).Text)

# Гант: строка 7 = 6-АДГ; 05.12 день 10:00 -> колонка 4 + 4*24 + 10 = 110
$yellow = $wsG.Cells(7, 110).Interior.Color
$orange = $wsG.Cells(7, 110 + 24).Interior.Color   # 06.12 вс 10:00
Write-Output ("gantt 05.12 10:00 fill=" + $yellow + " (ждём 13431551 FFF2CC)")
Write-Output ("gantt 06.12 10:00 fill=" + $orange + " (ждём 14083324 FCE4D6)")

# подпись полосы: 04.12 22:00 -> колонка 4 + 3*24 + 22 = 98
Write-Output ("bar cell merged=" + $wsG.Cells(7,98).MergeCells + " font color=" + $wsG.Cells(7,98).Font.Color + " text=" + $wsG.Cells(7,98).Text)

# праздник 10.12 в Графике (колонка 3+9=12) и в шапке Ганта (4+9*24=220)
Write-Output ("roster hdr 10.12 fill=" + $wsR.Cells(3,12).Interior.Color + " weekday=" + $wsR.Cells(2,12).Text)
Write-Output ("gantt hdr 10.12 fill=" + $wsG.Cells(4,220).Interior.Color)

# новый сотрудник в Графике
Write-Output ("roster r13 = [" + $wsR.Cells(13,1).Text + "] [" + $wsR.Cells(13,2).Text + "]")

# Сводка: 01.12 (строка 4) серая, 07.12 (строка 16) не серая
Write-Output ("summary r4 fill=" + $wsS.Cells(4,1).Interior.Color + " r16 date=" + $wsS.Cells(16,1).Text + " fill=" + $wsS.Cells(16,1).Interior.Color)

# прокрутка: активируем Гант, событие листа должно прокрутить на сегодня
try {
    $wsG.Activate()
    Start-Sleep -Milliseconds 300
    Write-Output ("gantt scrollcol after activate = " + $xl.ActiveWindow.ScrollColumn)
} catch { Write-Output ("scroll FAIL: " + $_.Exception.Message) }
try { $xl.Run("GoToday"); Start-Sleep -Milliseconds 200; Write-Output ("gantt scrollcol after GoToday = " + $xl.ActiveWindow.ScrollColumn) } catch { Write-Output ("GoToday FAIL: " + $_.Exception.Message) }

# выходной со сменой в Графике: Иванов 05.12 должен быть жёлтым
Write-Output ("roster r4 G fill=" + $wsR.Cells(4,7).Interior.Color + " (ждём 13431551)")

$wb.Close($false)
$xl.Quit()
Write-Output "DONE"
