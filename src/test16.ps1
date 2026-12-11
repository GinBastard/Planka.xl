$ErrorActionPreference = "Continue"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$src = "D:\Проекты (VBA -программы)\Проект Планирование\Планировщик v1.xlsm"
$tmp = "C:\Users\kolco\AppData\Local\Temp\opencode\planning\v1\test16.xlsm"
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

Write-Output "palette:"
for ($i = 1; $i -le 3; $i++) {
    Write-Output ("  " + $i + " -> " + $wsN.Cells(2 + $i, 4).Interior.Color)
}
Write-Output ("proc colors: " + $wsP.Cells(4,12).Value + "," + $wsP.Cells(5,12).Value + "," + $wsP.Cells(6,12).Value + "," + $wsP.Cells(7,12).Value)
Write-Output ("proc4 L fill=" + $wsP.Cells(4,12).Interior.Color + " palette1=" + $wsN.Cells(3,4).Interior.Color)

# полоса процесса 4 (строка Ганта 7) — цвет первой закрашенной клетки
$bar = 0
for ($c = 4; $c -le 700; $c++) {
    $cl = $wsG.Cells(7, $c).Interior.Color
    if ($cl -ne 16777215 -and $cl -ne -4142) { $bar = $cl; break }
}
Write-Output ("gantt row7 first colored=" + $bar + " (ждём цвет L4 = " + $wsP.Cells(4,12).Interior.Color + ")")

# выходной/будний день в «Графике»
$cSat = 14   # 12.12.2026, суббота
$cMon = 7    # 07.12.2026, понедельник
$r = 4
Write-Output ("roster sat before: code=[" + $wsR.Cells($r,$cSat).Text + "] color=" + $wsR.Cells($r,$cSat).Interior.Color)
$wsR.Cells($r,$cSat).Value2 = "В"
Write-Output ("  после В в субботу: " + $wsR.Cells($r,$cSat).Interior.Color + " (ждём 14083324)")
$wsR.Cells($r,$cSat).Value2 = "Д"
Write-Output ("  вернули Д: " + $wsR.Cells($r,$cSat).Interior.Color)

$wsR.Cells($r,$cMon).Value2 = "В"
Write-Output ("  В в понедельник: " + $wsR.Cells($r,$cMon).Interior.Color + " (ждём 15921906)")
$wsR.Cells($r,$cMon).Value2 = "Д"
Write-Output ("  вернули Д в пн: " + $wsR.Cells($r,$cMon).Interior.Color)

# форма процесса: загрузка строки 4 без показа
$comp = $wb.VBProject.VBComponents.Add(1)
$comp.Name = "tmpT16"
$code = @'
Sub TestProcForm()
    Dim s As String
    frmProc.EditRow = 4
    Load frmProc
    s = "cap=" & frmProc.Caption & ";order=" & frmProc.Controls("tbOrder").Text & ";client=" & frmProc.Controls("tbClient").Text
    s = s & ";qty=" & frmProc.Controls("tbQty").Text & ";line=" & frmProc.Controls("cboLine").Text
    s = s & ";prod=" & frmProc.Controls("cboProd").Text & ";color=" & frmProc.Controls("cboColor").Text
    s = s & ";prev=" & frmProc.Controls("lblPrev").BackColor
    s = s & ";auto=" & frmProc.Controls("chkAuto").Value
    s = s & ";day=" & frmProc.Controls("cboDay").Text & "." & frmProc.Controls("cboMon").Text & "." & frmProc.Controls("cboYear").Text
    s = s & " " & frmProc.Controls("cboHour").Text & ":" & frmProc.Controls("cboMin").Text
    Unload frmProc
    Worksheets("Настройки").Cells(30, 1).Value = s
End Sub
'@
$comp.CodeModule.AddFromString($code)
try {
    $xl.Run("TestProcForm")
    Write-Output ("form -> " + $wsN.Cells(30,1).Text)
} catch {
    Write-Output ("form FAIL: " + $_.Exception.Message)
}
$wb.VBProject.VBComponents.Remove($comp)

# кнопки «Процессов» не мешают друг другу
Write-Output "proc buttons:"
for ($i = 1; $i -le $wsP.Buttons().Count; $i++) {
    $b = $wsP.Buttons($i)
    Write-Output ("  [" + $b.Caption + "] left=" + $b.Left + " top=" + $b.Top + " w=" + $b.Width)
}
Write-Output "roster buttons:"
for ($i = 1; $i -le $wsR.Buttons().Count; $i++) {
    $b = $wsR.Buttons($i)
    Write-Output ("  [" + $b.Caption + "] left=" + $b.Left + " w=" + $b.Width)
}

$wb.Close($false)
$xl.Quit()
Write-Output "DONE"
