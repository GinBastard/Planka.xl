$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$root   = Split-Path -Parent $MyInvocation.MyCommand.Path
$src    = Join-Path $root "base.xlsx"
$target = "D:\Проекты (VBA -программы)\Проект Планирование\Планировщик v1.xlsm"

Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -eq 0 } | Stop-Process -Force
Start-Sleep -Milliseconds 800

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$xl.AutomationSecurity = 1

$wb = $xl.Workbooks.Open($src)

function Read-Code([string]$path) {
    $code = [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8)
    $code = $code -replace "`r`n", "`n"
    $code = $code -replace "`n", "`r`n"
    return $code
}

function Add-Module($wb, [string]$name, [string]$path) {
    $code = Read-Code $path
    $comp = $wb.VBProject.VBComponents.Add(1)
    $comp.Name = $name
    if ($comp.CodeModule.CountOfLines -gt 0) {
        $comp.CodeModule.DeleteLines(1, $comp.CodeModule.CountOfLines)
    }
    $comp.CodeModule.AddFromString($code)
    Write-Output ("module " + $name + " lines=" + $comp.CodeModule.CountOfLines)
}

Add-Module $wb "modUtil"    (Join-Path $root "modUtil.bas")
Add-Module $wb "modEngine"  (Join-Path $root "modEngine.bas")
Add-Module $wb "modGantt"   (Join-Path $root "modGantt.bas")
Add-Module $wb "modActions" (Join-Path $root "modActions.bas")

# ---------- форма ввода даты и времени ----------
$form = $wb.VBProject.VBComponents.Add(3)
$form.Name = "frmDateTime"
if ($form.CodeModule.CountOfLines -gt 0) {
    $form.CodeModule.DeleteLines(1, $form.CodeModule.CountOfLines)
}
$form.CodeModule.AddFromString((Read-Code (Join-Path $root "frmDateTime.bas")))
Write-Output ("form frmDateTime lines=" + $form.CodeModule.CountOfLines)

# ---------- форма добавления праздника ----------
$form2 = $wb.VBProject.VBComponents.Add(3)
$form2.Name = "frmHoliday"
if ($form2.CodeModule.CountOfLines -gt 0) {
    $form2.CodeModule.DeleteLines(1, $form2.CodeModule.CountOfLines)
}
$form2.CodeModule.AddFromString((Read-Code (Join-Path $root "frmHoliday.bas")))
Write-Output ("form frmHoliday lines=" + $form2.CodeModule.CountOfLines)

# ---------- форма процесса ----------
$form3 = $wb.VBProject.VBComponents.Add(3)
$form3.Name = "frmProc"
if ($form3.CodeModule.CountOfLines -gt 0) {
    $form3.CodeModule.DeleteLines(1, $form3.CodeModule.CountOfLines)
}
$form3.CodeModule.AddFromString((Read-Code (Join-Path $root "frmProc.bas")))
Write-Output ("form frmProc lines=" + $form3.CodeModule.CountOfLines)

# ---------- форма продукта ----------
$form4 = $wb.VBProject.VBComponents.Add(3)
$form4.Name = "frmProduct"
if ($form4.CodeModule.CountOfLines -gt 0) {
    $form4.CodeModule.DeleteLines(1, $form4.CodeModule.CountOfLines)
}
$form4.CodeModule.AddFromString((Read-Code (Join-Path $root "frmProduct.bas")))
Write-Output ("form frmProduct lines=" + $form4.CodeModule.CountOfLines)

# ---------- форма сотрудника ----------
$form5 = $wb.VBProject.VBComponents.Add(3)
$form5.Name = "frmEmployee"
if ($form5.CodeModule.CountOfLines -gt 0) {
    $form5.CodeModule.DeleteLines(1, $form5.CodeModule.CountOfLines)
}
$form5.CodeModule.AddFromString((Read-Code (Join-Path $root "frmEmployee.bas")))
Write-Output ("form frmEmployee lines=" + $form5.CodeModule.CountOfLines)

# ---------- код листа «Процессы» ----------
$wsP = $wb.Worksheets.Item("Процессы")
$sheetComp = $wb.VBProject.VBComponents.Item($wsP.CodeName)
if ($sheetComp.CodeModule.CountOfLines -gt 0) {
    $sheetComp.CodeModule.DeleteLines(1, $sheetComp.CodeModule.CountOfLines)
}
$sheetComp.CodeModule.AddFromString((Read-Code (Join-Path $root "sheet_proc.bas")))
Write-Output ("sheet module " + $wsP.CodeName + " lines=" + $sheetComp.CodeModule.CountOfLines)

# ---------- код листа «Гант» ----------
$wsG0 = $wb.Worksheets.Item("Гант")
$ganttComp = $wb.VBProject.VBComponents.Item($wsG0.CodeName)
if ($ganttComp.CodeModule.CountOfLines -gt 0) {
    $ganttComp.CodeModule.DeleteLines(1, $ganttComp.CodeModule.CountOfLines)
}
$ganttComp.CodeModule.AddFromString((Read-Code (Join-Path $root "sheet_gantt.bas")))
Write-Output ("sheet module " + $wsG0.CodeName + " lines=" + $ganttComp.CodeModule.CountOfLines)

# ---------- код листа «Праздники» ----------
$wsH0 = $wb.Worksheets.Item("Праздники")
$holComp = $wb.VBProject.VBComponents.Item($wsH0.CodeName)
if ($holComp.CodeModule.CountOfLines -gt 0) {
    $holComp.CodeModule.DeleteLines(1, $holComp.CodeModule.CountOfLines)
}
$holComp.CodeModule.AddFromString((Read-Code (Join-Path $root "sheet_hol.bas")))
Write-Output ("sheet module " + $wsH0.CodeName + " lines=" + $holComp.CodeModule.CountOfLines)

# ---------- код листа «График» ----------
$wsR0 = $wb.Worksheets.Item("График")
$rosComp = $wb.VBProject.VBComponents.Item($wsR0.CodeName)
if ($rosComp.CodeModule.CountOfLines -gt 0) {
    $rosComp.CodeModule.DeleteLines(1, $rosComp.CodeModule.CountOfLines)
}
$rosComp.CodeModule.AddFromString((Read-Code (Join-Path $root "sheet_roster.bas")))
Write-Output ("sheet module " + $wsR0.CodeName + " lines=" + $rosComp.CodeModule.CountOfLines)

function Add-Button($ws, [double]$left, [double]$top, [double]$w, [double]$h, [string]$caption, [string]$macro) {
    try {
        $b = $ws.Buttons().Add($left, $top, $w, $h)
        $b.Caption = $caption
        $b.OnAction = $macro
        $b.Font.Size = 10
        Write-Output ("button ok: " + $caption)
    } catch {
        Write-Output ("button FAIL: " + $caption + " : " + $_.Exception.Message)
    }
}

Add-Button $wsP 420 2 120 26 "Новый процесс" "AddProc"
Add-Button $wsP 546 2 86 26 "Изменить" "EditProc"
Add-Button $wsP 638 2 80 26 "Удалить" "DeleteProc"
Add-Button $wsP 722 2 180 26 "Пересчитать и нарисовать" "RunAll"
Add-Button $wsP 908 2 124 26 "Очистить Гант" "ClearGantt"
Add-Button $wsP 1038 2 124 26 "Дата и время…" "EnterDateTime"
Add-Button $wsP 1168 2 130 26 "По хронологии" "SortProcesses"
Add-Button $wsP 1304 2 124 26 "По линиям" "SortProcByLine"

$wsG = $wb.Worksheets.Item("Гант")
Add-Button $wsG 2 1.5 62 15 "Сегодня" "GoToday"
Add-Button $wsG 70 1.5 98 15 "К процессам" "GoProcesses"

$wsR = $wb.Worksheets.Item("График")
Add-Button $wsR 240 1 44 20 "Д"      "'MarkSel ""Д""'"
Add-Button $wsR 288 1 44 20 "Н"      "'MarkSel ""Н""'"
Add-Button $wsR 336 1 44 20 "В"      "'MarkSel ""В""'"
Add-Button $wsR 384 1 44 20 "Б"      "'MarkSel ""Б""'"
Add-Button $wsR 432 1 44 20 "О"      "'MarkSel ""О""'"
Add-Button $wsR 480 1 48 20 "С"      "'MarkSel ""С""'"
Add-Button $wsR 528 1 52 20 "Очистить" "ClearSel"
Add-Button $wsR 584 1 150 20 "Обновить и пересчитать" "UpdateRosterAndRun"

$wsE = $wb.Worksheets.Item("Сотрудники")
Add-Button $wsE 360 1 96 20 "Новый сотрудник" "AddEmployee"
Add-Button $wsE 462 1 76 20 "Изменить" "EditEmployee"
Add-Button $wsE 544 1 150 20 "Обновить в графике" "UpdateRoster"
Add-Button $wsE 700 1 80 20 "Удалить" "DeleteEmployee"

$wsP2 = $wb.Worksheets.Item("Продукты")
Add-Button $wsP2 420 1 100 20 "Новый продукт" "AddProduct"
Add-Button $wsP2 526 1 76 20 "Изменить" "EditProduct"
Add-Button $wsP2 608 1 220 20 "Новый на основе имеющегося" "CloneProduct"
Add-Button $wsP2 834 1 80 20 "Удалить" "DeleteProduct"

$wsH = $wb.Worksheets.Item("Праздники")
Add-Button $wsH 200 1 92 20 "Добавить" "AddHoliday"
Add-Button $wsH 296 1 84 20 "Удалить" "DeleteHoliday"

$sheetList = ""
foreach ($s in $wb.Worksheets) {
    if ($sheetList -ne "") { $sheetList = $sheetList + " | " }
    $sheetList = $sheetList + $s.Name
}
$moduleList = ""
foreach ($m in $wb.VBProject.VBComponents) {
    if ($moduleList -ne "") { $moduleList = $moduleList + " | " }
    $moduleList = $moduleList + $m.Name
}
$btnCount = "" + $wsP.Buttons().Count + " / " + $wsG.Buttons().Count + " / " + $wsR.Buttons().Count + " / " + $wsE.Buttons().Count + " / " + $wsH.Buttons().Count + " / " + $wsP2.Buttons().Count

$wsP.Activate()
$wb.SaveAs($target, 52)

Write-Output ("SAVED: " + $target)
Write-Output ("SHEETS: " + $sheetList)
Write-Output ("MODULES: " + $moduleList)
Write-Output ("BUTTONS: " + $btnCount)

$wb.Close($false)
$xl.Quit()
Write-Output "DONE"
