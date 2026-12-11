$ErrorActionPreference = "Continue"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$src = "D:\Проекты (VBA -программы)\Проект Планирование\Планировщик v1.xlsm"
$tmp = "C:\Users\kolco\AppData\Local\Temp\opencode\planning\v1\test11.xlsm"
Copy-Item -LiteralPath $src -Destination $tmp -Force

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$wb = $xl.Workbooks.Open($tmp)
$wsP = $wb.Worksheets.Item("Процессы")
$wsG = $wb.Worksheets.Item("Гант")
$wsR = $wb.Worksheets.Item("График")
$wsH = $wb.Worksheets.Item("Праздники")

# ---- сценарий из вопроса: 2500 м, 6-АДГ, старт 11.12.2026 12:00
$wsP.Cells(5, 1).Value2 = 5
$wsP.Cells(5, 2).Value2 = "1005"
$wsP.Cells(5, 3).Value2 = "ООО Тест"
$wsP.Cells(5, 4).Value2 = "6-АДГ"
$wsP.Cells(5, 5).Value2 = "P-450-2.0"
$wsP.Cells(5, 6).Value2 = 2500
$wsP.Cells(5, 7).Value2 = "м"
$dt = New-Object DateTime 2026, 12, 11, 12, 0, 0
$wsP.Cells(5, 8).Value2 = $dt.ToOADate()

try { $xl.Run("RunAll"); Write-Output "run OK" } catch { Write-Output ("run FAIL: " + $_.Exception.Message) }

Write-Output ("proc5 status=[" + $wsP.Cells(5,16).Text + "]")
Write-Output ("proc5 msg=[" + $wsP.Cells(5,17).Text + "]")
Write-Output ("proc5 wrap=" + $wsP.Cells(5,17).WrapText + " rowH=" + $wsP.Rows(5).RowHeight)

# ---- заметка на полосе Ганта (строка 7 — линия 6-АДГ)
$barCol = 0
$barTxt = ""
$commentTxt = "<нет>"
for ($c = 250; $c -le 265; $c++) {
    if ($wsG.Cells(7, $c).Text -ne "") {
        $barCol = $c
        $barTxt = $wsG.Cells(7, $c).Text
        try { if ($wsG.Cells(7, $c).Comment -ne $null) { $commentTxt = $wsG.Cells(7, $c).Comment.Text() } } catch { $commentTxt = "<ошибка чтения>" }
        break
    }
}
Write-Output ("bar col=" + $barCol + " text=[" + $barTxt + "] comment=[" + $commentTxt + "]")

# ---- кнопки на «Ганте» в закреплённой зоне
Write-Output ("freeze=" + $wsG.Parent.Windows(1).FreezePanes)
Write-Output ("btn Сегодня left=" + $wsG.Buttons().Item("Сегодня").Left + " top=" + $wsG.Buttons().Item("Сегодня").Top)
Write-Output ("scroll today ->")
$wsG.Activate()
$xl.Run("ScrollGanttToToday")
Write-Output ("after scroll: ScrollColumn=" + $wsG.Parent.Windows(1).ScrollColumn + " btn left=" + $wsG.Buttons().Item("Сегодня").Left)

# ---- праздники: добавление через AddHolidayAt (порядок по дате)
$hdt = New-Object DateTime 2026, 12, 25
$ok = $xl.Run("AddHolidayAt", $hdt.ToOADate(), "Тестовый праздник")
Write-Output ("AddHolidayAt -> " + $ok)
$lastH = $wsH.Cells($wsH.Rows.Count, 1).End(-4162).Row
$d1 = $wsH.Cells($lastH - 1, 1).Text
$d2 = $wsH.Cells($lastH, 1).Text
Write-Output ("holidays tail: " + $d1 + " | " + $d2)
# 25.12 в «Графике»: колонка 3 + 24 = 27
Write-Output ("roster 25.12 hdr fill=" + $wsR.Cells(3,27).Interior.Color + " (ждём 14083324)")

# ---- предупреждение «Выходные»: выходной без людей в графике
# чистим 20.12 (колонка 3+19=22) у всех сотрудников
$lastEmp = $wsR.Cells($wsR.Rows.Count, 2).End(-4162).Row
for ($r = 4; $r -le $lastEmp; $r++) { $wsR.Cells($r, 22).Value2 = "" }
$wsP.Cells(6, 1).Value2 = 6
$wsP.Cells(6, 2).Value2 = "1006"
$wsP.Cells(6, 3).Value2 = "ООО Тест"
$wsP.Cells(6, 4).Value2 = "6-АДГ"
$wsP.Cells(6, 5).Value2 = "P-450-2.0"
$wsP.Cells(6, 6).Value2 = 1200
$wsP.Cells(6, 7).Value2 = "м"
$d3 = New-Object DateTime 2026, 12, 20, 8, 0, 0
$wsP.Cells(6, 8).Value2 = $d3.ToOADate()
try { $xl.Run("RunAll"); Write-Output "run2 OK" } catch { Write-Output ("run2 FAIL: " + $_.Exception.Message) }
Write-Output ("proc6 status=[" + $wsP.Cells(6,16).Text + "]")
Write-Output ("proc6 msg=[" + $wsP.Cells(6,17).Text + "]")

$wb.Close($false)
$xl.Quit()
Write-Output "DONE"
