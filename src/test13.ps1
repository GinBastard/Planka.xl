$ErrorActionPreference = "Continue"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$src = "D:\Проекты (VBA -программы)\Проект Планирование\Планировщик v1.xlsm"
$tmp = "C:\Users\kolco\AppData\Local\Temp\opencode\planning\v1\test13.xlsm"
Copy-Item -LiteralPath $src -Destination $tmp -Force

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$wb = $xl.Workbooks.Open($tmp)
$wsP = $wb.Worksheets.Item("Процессы")
$wsG = $wb.Worksheets.Item("Гант")
$wsR = $wb.Worksheets.Item("График")
$wsH = $wb.Worksheets.Item("Праздники")

try { $xl.Run("RunAll"); Write-Output "run OK" } catch { Write-Output ("run FAIL: " + $_.Exception.Message) }

Write-Output "buttons after redraw:"
$n = $wsG.Buttons().Count
for ($i = 1; $i -le $n; $i++) {
    $b = $wsG.Buttons($i)
    Write-Output ("  [" + $b.Caption + "] left=" + $b.Left + " top=" + $b.Top + " w=" + $b.Width + " h=" + $b.Height)
}
Write-Output ("colC right edge ~= " + ($wsG.Range("A1:C1").Width))

Write-Output "holiday insert 25.12:"
$hdt = New-Object DateTime 2026, 12, 25
$ok = $xl.Run("AddHolidayAt", $hdt.ToOADate(), "Тестовый праздник")
Write-Output ("  AddHolidayAt -> " + $ok)
$lastH = $wsH.Cells($wsH.Rows.Count, 1).End(-4162).Row
Write-Output ("  rows: " + $wsH.Cells($lastH-2,1).Text + " | " + $wsH.Cells($lastH-1,1).Text + " | " + $wsH.Cells($lastH,1).Text)
# найти 25.12 и соседей
for ($r = 4; $r -le $lastH; $r++) {
    if ($wsH.Cells($r,1).Text -eq "25.12.2026") {
        Write-Output ("  found at row " + $r + ": prev=" + $wsH.Cells($r-1,1).Text + " next=" + $wsH.Cells($r+1,1).Text)
        break
    }
}
# 25.12.2026 -> день 25 (с 01.12 = 24 дня), колонка в Ганте: 4 + 24*24 = 580
Write-Output ("  gantt 25.12 hdr fill=" + $wsG.Cells(4,580).Interior.Color + " (ждём 14083324)")
Write-Output ("  roster 25.12 hdr fill=" + $wsR.Cells(3,27).Interior.Color + " (ждём 14083324)")
Write-Output ("  buttons still: " + $wsG.Buttons(1).Left + " / " + $wsG.Buttons(2).Left)

$wb.Close($false)
$xl.Quit()
Write-Output "DONE"
