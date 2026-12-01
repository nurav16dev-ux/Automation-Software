param(
    [Parameter(Mandatory=$true)][string]$TemplatePath,
    [Parameter(Mandatory=$true)][string]$InputPath,
    [Parameter(Mandatory=$true)][string]$OutputPath,
    [Parameter(Mandatory=$true)][int]$BusinessDay
)

$ErrorActionPreference = 'Stop'
$excel = $null
$book = $null

function Read-Day($value) {
    if ($value -is [double] -or $value -is [int]) { return [int][Math]::Floor($value) }
    if ($value -is [string]) {
        $parsed = [datetime]::MinValue
        $formats = [string[]]@('d-M-yyyy','d/M/yyyy','d-M-yy','d/M/yy','yyyy-MM-dd','d MMM yyyy')
        if ([datetime]::TryParseExact($value.Trim(), $formats, [Globalization.CultureInfo]::InvariantCulture,
                [Globalization.DateTimeStyles]::None, [ref]$parsed)) {
            return [int]$parsed.Date.ToOADate()
        }
    }
    return 0
}

function Write-Day($definition, $incoming) {
    $sheet = $book.Worksheets.Item($definition.Name)
    $last = [int]$sheet.Cells.Item($sheet.Rows.Count, $definition.Date).End(-4162).Row
    $last = [Math]::Max($last, $definition.Start)
    $dates = $sheet.Range($sheet.Cells.Item($definition.Start, $definition.Date),
                          $sheet.Cells.Item($last, $definition.Date)).Value2
    $slots = [Collections.Generic.List[int]]::new()
    $lastDated = $definition.Start - 1
    $offset = $definition.Start
    foreach ($value in $dates) {
        $day = Read-Day $value
        if ($day) {
            $lastDated = $offset
            if ($day -eq $BusinessDay) { $slots.Add($offset) }
        }
        $offset++
    }
    if ($incoming.Count -eq 0) {
        if ($slots.Count -gt 0) {
            throw "$($definition.Name) has existing records for this date, but the upload has none. Check that the statement covers this business date."
        }
        return
    }
    if ($slots.Count -gt 0 -and $slots[$slots.Count-1] -gt $definition.Limit) {
        throw "$($definition.Name) has dated rows beyond the Tracker formula range supported by this export."
    }
    $carryFormula = $null
    if ($definition.Helper) {
        foreach ($row in @($slots | Select-Object -First 20) + @($definition.Start, $definition.Start + 1)) {
            $candidate = $sheet.Cells.Item($row, $definition.Helper).FormulaR1C1
            if ($candidate -is [string] -and $candidate.StartsWith('=')) {
                $carryFormula = $candidate
                break
            }
        }
        if (-not $carryFormula) { throw "$($definition.Name) is missing its purchase helper formula." }
    }
    $next = $lastDated + 1
    while ($slots.Count -lt $incoming.Count) {
        if ($next -gt $definition.Limit) { throw "$($definition.Name) exceeds the supported Tracker input range." }
        $slots.Add($next)
        $next++
    }
    $columnEnd = $definition.Column + $definition.Width - 1
    $start = 0
    while ($start -lt $slots.Count) {
        $end = $start + 1
        while ($end -lt $slots.Count -and $slots[$end] -eq $slots[$end-1] + 1) { $end++ }
        $height = $end - $start
        $data = New-Object 'object[,]' $height, $definition.Width
        for ($i = $start; $i -lt $end -and $i -lt $incoming.Count; $i++) {
            for ($c = 0; $c -lt $definition.Width; $c++) {
                $value = $incoming[$i][$c]
                if ($value -is [string] -and $value.Length) { $value = "'" + $value }
                elseif ($value -is [ValueType]) { $value = [double]$value }
                $data[($i - $start), $c] = $value
            }
        }
        $first = $slots[$start]
        $final = $slots[$end-1]
        $sheet.Range($sheet.Cells.Item($first, $definition.Column),
                     $sheet.Cells.Item($final, $columnEnd)).Value2 = $data
        if ($carryFormula) {
            # Existing rows keep their row-specific helper formulas. Newly added rows extend the same calculation.
            $added = [Math]::Max($first, $lastDated + 1)
            if ($final -ge $added) {
                $sheet.Range($sheet.Cells.Item($added, $definition.Helper),
                             $sheet.Cells.Item($final, $definition.Helper)).FormulaR1C1 = $carryFormula
            }
        }
        $start = $end
    }
}

try {
    $data = Get-Content -LiteralPath $InputPath -Raw -Encoding UTF8 | ConvertFrom-Json
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AskToUpdateLinks = $false
    $excel.AutomationSecurity = 3
    $starter = $excel.Workbooks.Add()
    $excel.Calculation = -4135
    $book = $excel.Workbooks.Open($TemplatePath, 0, $true)
    if ($book.Date1904) { throw 'This Tracker uses a different Excel date system.' }
    $tracker = $book.Worksheets.Item('Tracker')
    $monthStart = [datetime]::FromOADate((Read-Day ($tracker.Cells.Item(1, 9).Value2)))
    $selected = [datetime]::FromOADate($BusinessDay)
    if ($monthStart.ToString('yyyy-MM') -ne $selected.ToString('yyyy-MM')) {
        throw 'The selected business date does not belong to the reference Tracker month.'
    }
    $dayColumn = 9 + 7 * ($selected.Day - 1)
    if ($tracker.Cells.Item(2, $dayColumn).Value2 -ne 'Op Diff') {
        throw 'The reference Tracker is missing the selected daily column block.'
    }
    $definitions = @(
        @{ Name='Mrobo'; Date=8; Start=2; Column=2; Width=12; Helper=14; Limit=100000 },
        @{ Name='RealRobo'; Date=2; Start=2; Column=2; Width=14; Helper=16; Limit=100000 },
        @{ Name='ICICI'; Date=3; Start=24; Column=1; Width=10; Limit=101038 },
        @{ Name='ICICI (2)'; Date=3; Start=24; Column=1; Width=10; Limit=101038 },
        @{ Name='HDFC'; Date=1; Start=24; Column=1; Width=8; Limit=105068 },
        @{ Name='IDFC'; Date=1; Start=24; Column=1; Width=8; Limit=105068 }
    )
    foreach ($definition in $definitions) {
        Write-Day $definition @($data.($definition.Name))
    }
    $tracker.Activate()
    $excel.Calculate()
    $excel.CalculateBeforeSave = $false
    $format = if ([IO.Path]::GetExtension($OutputPath) -eq '.xlsb') { 50 } else { 51 }
    $book.SaveAs($OutputPath, $format)
} catch {
    Write-Output ('TRACKER: ' + $_.Exception.Message)
    exit 1
} finally {
    if ($book) { $book.Close($false) }
    if ($starter) { $starter.Close($false) }
    if ($excel) { $excel.Quit() }
}
