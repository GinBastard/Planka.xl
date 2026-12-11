# Экспорт кода VBA из рабочей книги в папку src.
#
# Запуск:  powershell -NoProfile -ExecutionPolicy Bypass -File src\export_vba.ps1
#
# Книгу скрипт не меняет: копирует её во временную папку, открывает копию
# без макросов и выгружает код всех компонентов. Формы сохраняются как .bas
# (только код, как и раньше в этом проекте), классы — как .cls.
#
# После выгрузки вызывается fix_vba_case.py: Excel при экспорте иногда пишет
# имена свойств в нижнем регистре (Me.caption вместо Me.Caption). Для VBA это
# одно и то же, но читать такое неприятно. Без Python скрипт тоже работает —
# просто оставит регистр как есть.
#
# Кириллица в этом файле допустима только потому, что файл сохранён
# в UTF-8 с BOM (PS 5.1 иначе прочитает его как ANSI — см. журнал, раздел 14).

$ErrorActionPreference = 'Stop'

$src  = Split-Path -Parent $MyInvocation.MyCommand.Path
$repo = Split-Path -Parent $src
# Резервные копии лежат в той же папке и подходят под маску — отсеиваем их по слову в имени.
$book = Get-ChildItem -Path $repo -Filter '10_*.xlsm' -File |
    Where-Object { $_.Name -notmatch 'резерв|копи|копия|backup' } |
    Sort-Object LastWriteTime -Descending |
    Select-Object -First 1
if (-not $book) { throw 'Рабочая книга 10_*.xlsm не найдена рядом с папкой src' }
Write-Output ('источник: ' + $book.Name)

$temp = Join-Path $env:TEMP ('planka_export_' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $temp | Out-Null
$copy = Join-Path $temp 'export.xlsm'
Copy-Item -LiteralPath $book.FullName -Destination $copy

# Листы, у которых есть код: имя листа -> файл в src.
$sheetFiles = @{
    'Сотрудники' = 'sheet_employees.bas'
    'Праздники'  = 'sheet_hol.bas'
    'График'     = 'sheet_roster.bas'
    'Процессы'   = 'sheet_proc.bas'
    'Гант'       = 'sheet_gantt.bas'
    'Сырьё'      = 'sheet_material.bas'
}

$utf8 = New-Object System.Text.UTF8Encoding($false)
$written = New-Object System.Collections.ArrayList
$skipped = New-Object System.Collections.ArrayList

$app = New-Object -ComObject Excel.Application
$app.Visible = $false
$app.DisplayAlerts = $false
$app.EnableEvents = $false
$app.AutomationSecurity = 3

try {
    $wb = $app.Workbooks.Open($copy, 0, $true)

    $sheetIndex = @{}
    $i = 0
    foreach ($ws in $wb.Worksheets) {
        $i = $i + 1
        $sheetIndex[$ws.CodeName] = @{ Num = $i; Tab = $ws.Name }
    }

    foreach ($c in $wb.VBProject.VBComponents) {
        $name = $c.Name
        $type = $c.Type
        $n = $c.CodeModule.CountOfLines
        $code = ''
        if ($n -gt 0) { $code = $c.CodeModule.Lines(1, $n) }

        $file = ''
        $info = $sheetIndex[$name]
        if ($info -ne $null) {
            $file = $sheetFiles[$info.Tab]
            if (-not $file) {
                if ($code -match '(?m)^\s*(Public |Private |Friend )?(Sub|Function|Property) ') {
                    [void]$skipped.Add(('лист {0} — добавьте имя файла в $sheetFiles' -f $info.Tab))
                }
                continue
            }
        } elseif ($type -eq 100) {
            $file = 'workbook_open.bas'
        } elseif ($type -eq 2) {
            $file = $name + '.cls'
        } else {
            $file = $name + '.bas'
        }

        [IO.File]::WriteAllText((Join-Path $src $file), $code, $utf8)
        [void]$written.Add($file)
    }

    $wb.Close($false)
} finally {
    $app.EnableEvents = $true
    $app.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
    [GC]::Collect()
    Remove-Item $temp -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Output ('выгружено файлов: ' + $written.Count)
$written | ForEach-Object { Write-Output ('  ' + $_) }
if ($skipped.Count -gt 0) {
    Write-Output 'пропущено:'
    $skipped | ForEach-Object { Write-Output ('  ' + $_) }
}

$fixer = Join-Path $src 'fix_vba_case.py'
$python = Get-Command python -ErrorAction SilentlyContinue
if ($python -and (Test-Path $fixer)) {
    $paths = $written | ForEach-Object { Join-Path $src $_ }
    & $python.Source $fixer @paths
    Write-Output 'регистр имён свойств приведён к обычному виду'
} else {
    Write-Output 'Python не найден — регистр имён свойств оставлен как выгрузил Excel'
}
