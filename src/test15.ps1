$ErrorActionPreference = "Continue"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$src = "D:\Проекты (VBA -программы)\Проект Планирование\Планировщик v1.xlsm"
$tmp = "C:\Users\kolco\AppData\Local\Temp\opencode\planning\v1\test15.xlsm"
Copy-Item -LiteralPath $src -Destination $tmp -Force

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$xl.AutomationSecurity = 1
$wb = $xl.Workbooks.Open($tmp)
$wsP = $wb.Worksheets.Item("Процессы")
$wsG = $wb.Worksheets.Item("Гант")
$wsR = $wb.Worksheets.Item("График")
$wsH = $wb.Worksheets.Item("Праздники")

try { $xl.Run("RunAll"); Write-Output "run OK" } catch { Write-Output ("run FAIL: " + $_.Exception.Message) }

# временный модуль: инициализация формы без показа
$comp = $wb.VBProject.VBComponents.Add(1)
$comp.Name = "tmpTest"
$code = @'
Sub TestForm()
    Dim f As Object, s As String, i As Long
    Set f = VBA.UserForms.Add("frmHoliday")
    s = "cap=" & f.Caption & ";n=" & f.Controls.Count & ";"
    For i = 0 To f.Controls.Count - 1
        s = s & f.Controls(i).Name & ","
    Next i
    Unload f
    Worksheets("Настройки").Cells(30, 1).Value = s
End Sub
'@
$comp.CodeModule.AddFromString($code)
try {
    $xl.Run("TestForm")
    Write-Output ("form init -> " + $wb.Worksheets.Item("Настройки").Cells(30,1).Text)
} catch {
    Write-Output ("form init FAIL: " + $_.Exception.Message)
}
$wb.VBProject.VBComponents.Remove($comp)

# праздник 25.12 и удаление выделенной строки
$hdt = New-Object DateTime 2026, 12, 25
$ok = $xl.Run("AddHolidayAt", $hdt.ToOADate(), "Тестовый праздник")
$wsH.Activate()
$row = 0
for ($r = 4; $r -le 40; $r++) {
    if ($wsH.Cells($r,1).Text -eq "25.12.2026") { $row = $r; break }
}
Write-Output ("holiday row=" + $row)
Write-Output ("before delete: gantt25 fill=" + $wsG.Cells(4,580).Interior.Color)
$wsH.Range($wsH.Cells($row,1), $wsH.Cells($row,2)).Select()
try { $xl.Run("DeleteHoliday", $true); Write-Output "delete OK" } catch { Write-Output ("delete FAIL: " + $_.Exception.Message) }
$still = ""
for ($r = 4; $r -le 40; $r++) {
    if ($wsH.Cells($r,1).Text -eq "25.12.2026") { $still = "yes"; break }
}
Write-Output ("holiday still there? [" + $still + "]")
Write-Output ("after delete: gantt25 fill=" + $wsG.Cells(4,580).Interior.Color + " обычная=" + $wsG.Cells(4,4).Interior.Color)

$wb.Close($false)
$xl.Quit()
Write-Output "DONE"
