$ErrorActionPreference = "Continue"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$src = "D:\Проекты (VBA -программы)\Проект Планирование\Планировщик v1.xlsm"
$tmp = "C:\Users\kolco\AppData\Local\Temp\opencode\planning\v1\test17.xlsm"
Copy-Item -LiteralPath $src -Destination $tmp -Force

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$xl.AutomationSecurity = 1
$wb = $xl.Workbooks.Open($tmp)
$wsP = $wb.Worksheets.Item("Процессы")
$wsG = $wb.Worksheets.Item("Гант")
$wsN = $wb.Worksheets.Item("Настройки")

try { $xl.Run("RunAll"); Write-Output "run OK" } catch { Write-Output ("run FAIL: " + $_.Exception.Message) }

Write-Output "procs: id / color / fill / palette(fill)"
for ($r = 4; $r -le 7; $r++) {
    $idx = $wsP.Cells($r,12).Value2
    $pal = 0
    if ($idx -ge 1 -and $idx -le 20) { $pal = $wsN.Cells(2 + $idx, 4).Interior.Color }
    Write-Output ("  row " + $r + ": id=" + $wsP.Cells($r,1).Text + " color=" + $idx + " fill=" + $wsP.Cells($r,12).Interior.Color + " palette=" + $pal)
}

# ищем полосу процесса 1 (строка Ганта 7)
$idx1 = $wsP.Cells(4,12).Value2
$pal1 = $wsN.Cells(2 + $idx1, 4).Interior.Color
$found = 0
for ($c = 4; $c -le 900; $c++) {
    if ($wsG.Cells(7, $c).Interior.Color -eq $pal1) { $found = $c; break }
}
Write-Output ("gantt row7 bar color found at col=" + $found + " (palette " + $pal1 + ")")
$cnt = 0
for ($c = 4; $c -le 900; $c++) {
    if ($wsG.Cells(7, $c).Interior.Color -eq $pal1) { $cnt++ }
}
Write-Output ("  cells of that color in row7 = " + $cnt)

# ручная смена цвета -> перекраска клетки «Цвет»
$wsP.Cells(4,12).Value2 = 5
Write-Output ("L4 -> 5, fill=" + $wsP.Cells(4,12).Interior.Color + " palette5=" + $wsN.Cells(7,4).Interior.Color)

# форма: изменение строки 4
$comp = $wb.VBProject.VBComponents.Add(1)
$comp.Name = "tmpT17"
$code = @'
Sub TestEditForm()
    Dim s As String
    gProcEditRow = 4
    Load frmProc
    s = "cap=" & frmProc.Caption & ";order=" & frmProc.Controls("tbOrder").Text
    s = s & ";client=" & frmProc.Controls("tbClient").Text
    s = s & ";line=" & frmProc.Controls("cboLine").Text & ";prod=" & frmProc.Controls("cboProd").Text
    s = s & ";qty=" & frmProc.Controls("tbQty").Text & ";color=" & frmProc.Controls("cboColor").Text
    s = s & ";day=" & frmProc.Controls("cboDay").Text & "." & frmProc.Controls("cboMon").Text & "." & frmProc.Controls("cboYear").Text
    s = s & " " & frmProc.Controls("cboHour").Text & ":" & frmProc.Controls("cboMin").Text
    Unload frmProc
    Worksheets("Настройки").Cells(30, 1).Value = s
End Sub

Sub TestNewForm()
    gProcEditRow = 0
    Load frmProc
    Worksheets("Настройки").Cells(31, 1).Value = "newcap=" & frmProc.Caption
    frmProc.Controls("tbOrder").Text = "2001"
    frmProc.Controls("tbClient").Text = "Тест"
    frmProc.Controls("cboLine").ListIndex = 0
    frmProc.Controls("cboProd").ListIndex = 0
    frmProc.Controls("tbQty").Text = "300"
    frmProc.Controls("tbPeople").Text = "1,5"
    frmProc.Controls("tbSpeed").Text = "2"
    frmProc.Controls("tbStreams").Text = "1"
    frmProc.Controls("cboDay").Text = "11"
    frmProc.Controls("cboMon").Text = "12"
    frmProc.Controls("cboYear").Text = "2026"
    frmProc.Controls("cboHour").Text = "12"
    frmProc.Controls("cboMin").Text = "00"
    frmProc.Controls("cboColor").ListIndex = 2
    frmProc.SaveProc
End Sub
'@
$comp.CodeModule.AddFromString($code)
try {
    $xl.Run("TestEditForm")
    Write-Output ("edit form -> " + $wsN.Cells(30,1).Text)
} catch { Write-Output ("edit form FAIL: " + $_.Exception.Message) }
try {
    $xl.Run("TestNewForm")
    Write-Output ("new form -> " + $wsN.Cells(31,1).Text)
    for ($r = 4; $r -le 10; $r++) {
        Write-Output ("  row " + $r + ": [" + $wsP.Cells($r,1).Text + "] [" + $wsP.Cells($r,2).Text + "] [" + $wsP.Cells($r,4).Text + "] [" + $wsP.Cells($r,5).Text + "] qty=" + $wsP.Cells($r,6).Text + " start=" + $wsP.Cells($r,8).Text + " color=" + $wsP.Cells($r,12).Value2)
    }
} catch { Write-Output ("new form FAIL: " + $_.Exception.Message) }
$wb.VBProject.VBComponents.Remove($comp)

try { $xl.Run("RunAll"); Write-Output "run2 OK" } catch { Write-Output ("run2 FAIL: " + $_.Exception.Message) }
Write-Output ("new proc status=[" + $wsP.Cells(8,16).Text + "] msg=[" + $wsP.Cells(8,17).Text + "] end=" + $wsP.Cells(8,15).Text)
Write-Output ("gantt comments=" + $wsG.Comments.Count)

$wb.Close($false)
$xl.Quit()
Write-Output "DONE"
