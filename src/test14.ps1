$ErrorActionPreference = "Continue"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$src = "D:\Проекты (VBA -программы)\Проект Планирование\Планировщик v1.xlsm"
$tmp = "C:\Users\kolco\AppData\Local\Temp\opencode\planning\v1\test14.xlsm"
Copy-Item -LiteralPath $src -Destination $tmp -Force

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$wb = $xl.Workbooks.Open($tmp)
$wsE = $wb.Worksheets.Item("Сотрудники")
$wsR = $wb.Worksheets.Item("График")
$wsG = $wb.Worksheets.Item("Гант")

try { $xl.Run("RunAll"); Write-Output "run OK" } catch { Write-Output ("run FAIL: " + $_.Exception.Message) }
Write-Output ("gantt comments after run1 = " + $wsG.Comments.Count)
try { $xl.Run("RunAll"); Write-Output "run2 OK" } catch { Write-Output ("run2 FAIL: " + $_.Exception.Message) }
Write-Output ("gantt comments after run2 = " + $wsG.Comments.Count)

# новый сотрудник -> «Добавить в график»
$wsE.Cells(12, 1).Value2 = "E9"
$wsE.Cells(12, 2).Value2 = "Новиков И.И."
$n1 = $xl.Run("SyncRoster")
Write-Output ("SyncRoster added=" + $n1)
Write-Output ("roster A12=[" + $wsR.Cells(12,1).Text + "] B12=[" + $wsR.Cells(12,2).Text + "]")
$n2 = $xl.Run("SyncRoster")
Write-Output ("SyncRoster second=" + $n2)

# переименование подтягивается
$wsE.Cells(12, 2).Value2 = "Новиков П.П."
$n3 = $xl.Run("SyncRoster")
Write-Output ("after rename B12=[" + $wsR.Cells(12,2).Text + "] added=" + $n3)

$wb.Close($false)
$xl.Quit()
Write-Output "DONE"
