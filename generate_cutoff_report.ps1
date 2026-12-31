param(
    [Parameter(Mandatory=$true)][string]$Previous,
    [Parameter(Mandatory=$true)][string]$Data,
    [Parameter(Mandatory=$true)][string]$Output
)
# Builds the next same-day cutoff of the Daily Stock Report from the previous
# cutoff's workbook. Every sheet, formula and typed value is kept; only the
# provider "Today" tabs and the Bank_today statement rows are replaced with
# the new inputs, then the whole workbook is recalculated and saved as .xlsm.
$ErrorActionPreference = 'Stop'
$excel = $null
$book = $null

function Text($Value) {
    # Strings are stored as text exactly as they appear in the input files.
    if ($Value -is [string]) { return "'" + $Value }
    return $Value
}

function Write-Block($Sheet, [int]$FirstRow, $Rows, [int]$Width) {
    $count = @($Rows).Count
    if (-not $count) { return }
    $values = New-Object 'object[,]' $count, $Width
    for ($i = 0; $i -lt $count; $i++) {
        $row = @($Rows[$i])
        for ($j = 0; $j -lt $Width; $j++) {
            if ($j -lt $row.Count -and $null -ne $row[$j]) {
                $value = $row[$j]
                if ($value -is [System.Management.Automation.PSCustomObject] -and $null -ne $value.oadate) {
                    $values[$i, $j] = [double]$value.oadate
                } else {
                    $values[$i, $j] = Text $value
                }
            }
        }
    }
    $Sheet.Range($Sheet.Cells.Item($FirstRow, 1), $Sheet.Cells.Item($FirstRow + $count - 1, $Width)).Value2 = $values
}

function Last-Row($Sheet, [int]$Column, [int]$Minimum) {
    $last = $Sheet.Cells.Item($Sheet.Rows.Count, $Column).End(-4162).Row
    return [Math]::Max($last, $Minimum)
}

function Fill-Formulas($Sheet, [int]$FirstRow, [int]$LastRow, [int]$FirstColumn, [int]$LastColumn) {
    # Copy the formulas of the first data row down to the last data row.
    if ($LastRow -le $FirstRow) { return }
    for ($column = $FirstColumn; $column -le $LastColumn; $column++) {
        $source = $Sheet.Cells.Item($FirstRow, $column)
        if (-not $source.HasFormula) { continue }
        $source.Copy($Sheet.Range($Sheet.Cells.Item($FirstRow + 1, $column), $Sheet.Cells.Item($LastRow, $column))) | Out-Null
    }
}

try {
    $payload = Get-Content -LiteralPath $Data -Raw -Encoding UTF8 | ConvertFrom-Json
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AskToUpdateLinks = $false
    $excel.EnableEvents = $false
    $excel.AutomationSecurity = 3
    $book = $excel.Workbooks.Open($Previous, 0, $true)
    $excel.Calculation = -4135
    foreach ($name in @('Main Report', 'Mrobotic Today', 'Real Robo Today', 'Bank_today', 'Payment Details')) {
        try { [void]$book.Worksheets.Item($name) } catch { throw "REPORT_INPUT: The previous report has no '$name' sheet." }
    }

    # --- Mrobotic Today: keep the EzyTM rows at the top, replace the MROBO rows.
    $mt = $book.Worksheets.Item('Mrobotic Today')
    $first = [int]$payload.mrobo_first_row
    $oldLast = Last-Row $mt 1 $first
    $newRows = @($payload.mrobo)
    $newLast = $first + $newRows.Count - 1
    $mt.Range($mt.Cells.Item($first, 1), $mt.Cells.Item($oldLast, 12)).ClearContents() | Out-Null
    if ($oldLast -gt $newLast) {
        $mt.Range($mt.Cells.Item($newLast + 1, 13), $mt.Cells.Item($oldLast, 18)).ClearContents() | Out-Null
    }
    Write-Block $mt $first $newRows 12
    $mt.Range($mt.Cells.Item($first, 7), $mt.Cells.Item($newLast, 7)).NumberFormat = 'dd-mm-yyyy'
    Fill-Formulas $mt $first $newLast 13 14
    $mt.Range($mt.Cells.Item($first, 15), $mt.Cells.Item($newLast, 15)).Value2 = 'Mrobo'

    # --- Real Robo Today: replace every data row.
    $rt = $book.Worksheets.Item('Real Robo Today')
    $oldLast = Last-Row $rt 1 2
    $newRows = @($payload.realrobo)
    $newLast = 1 + $newRows.Count
    $rt.Range($rt.Cells.Item(2, 1), $rt.Cells.Item($oldLast, 13)).ClearContents() | Out-Null
    if ($oldLast -gt $newLast) {
        $rt.Range($rt.Cells.Item($newLast + 1, 14), $rt.Cells.Item($oldLast, 16)).ClearContents() | Out-Null
    }
    Write-Block $rt 2 $newRows 13
    Fill-Formulas $rt 2 $newLast 14 14

    # --- Bank_today: replace the statement rows for the business date.
    $bt = $book.Worksheets.Item('Bank_today')
    $bankFirst = [int]$payload.bank_first_row
    $oldLast = Last-Row $bt 1 $bankFirst
    $newRows = @($payload.bank)
    $newLast = $bankFirst + $newRows.Count - 1
    $bt.Range($bt.Cells.Item($bankFirst, 1), $bt.Cells.Item([Math]::Max($oldLast, $newLast), 7)).ClearContents() | Out-Null
    Write-Block $bt $bankFirst $newRows 7
    $formulaLast = Last-Row $bt 8 $bankFirst
    if ($newLast -gt $formulaLast) {
        $lastColumn = $bt.Cells.Item($bankFirst, $bt.Columns.Count).End(-4159).Column
        $bt.Range($bt.Cells.Item($formulaLast, 8), $bt.Cells.Item($formulaLast, $lastColumn)).Copy(
            $bt.Range($bt.Cells.Item($formulaLast + 1, 8), $bt.Cells.Item($newLast, $lastColumn))) | Out-Null
    }

    # --- Main Report formulas from the database rules (if any were sent).
    $fixes = New-Object System.Collections.Generic.List[object]
    $planned = @($payload.formulas)
    if ($planned.Count) {
        $main = $book.Worksheets.Item('Main Report')
        foreach ($item in $planned) {
            if ($null -eq $item -or -not $item.cell) { continue }
            $cell = $main.Range([string]$item.cell)
            $current = [string]$cell.Formula
            if ($current -eq [string]$item.formula) { continue }
            if (-not $cell.HasFormula -and -not [string]::IsNullOrEmpty($current)) {
                # A typed value sits where the rule expects a formula: keep the person's entry.
                $fixes.Add([pscustomobject]@{ cell = $item.cell; party = $item.party; old = $current; formula = $item.formula; action = 'kept_typed_value' })
                continue
            }
            $rule = [string]$item.formula
            if (-not $item.strict -and $current.StartsWith($rule) -and $current.Substring($rule.Length) -match '^(\s*[+-]\s*[\d.,]+)+\s*$') {
                # Rule formula plus an amount added by hand (e.g. +1000000): keep it, but list it.
                $fixes.Add([pscustomobject]@{ cell = $item.cell; party = $item.party; old = $current; formula = $item.formula; action = 'kept_manual_amount' })
                continue
            }
            $cell.Formula = [string]$item.formula
            $fixes.Add([pscustomobject]@{ cell = $item.cell; party = $item.party; old = $current; formula = $item.formula; action = 'reset' })
        }
    }
    # Requirement (L) and Billing amount (AG) start blank on every party row.
    $blank = @($payload.blank)
    if ($blank.Count) {
        $main = $book.Worksheets.Item('Main Report')
        foreach ($item in $blank) {
            if ($null -ne $item -and $item.cell) { [void]$main.Range([string]$item.cell).ClearContents() }
        }
    }
    # Totals always add up their whole block, down to the last party.
    foreach ($item in @($payload.totals)) {
        if ($null -eq $item -or -not $item.cell) { continue }
        $book.Worksheets.Item('Main Report').Range([string]$item.cell).Formula = [string]$item.formula
        $fixes.Add([pscustomobject]@{ cell = $item.cell; party = $item.party; old = $item.old; formula = $item.formula; action = 'total_range' })
    }
    # Amounts stored as text (tab, spaces, 1,00,000) are left out of totals: make them numbers.
    foreach ($item in @($payload.numbers)) {
        if ($null -eq $item -or -not $item.cell) { continue }
        $cell = $book.Worksheets.Item('Main Report').Range([string]$item.cell)
        if ([string]$cell.NumberFormat -eq '@') { $cell.NumberFormat = '#,##0' }
        $cell.Value2 = [double]$item.value
        $fixes.Add([pscustomobject]@{ cell = $item.cell; party = $item.party; old = [string]$item.old; formula = [string]$item.value; action = 'text_to_number' })
    }
    # Typed figures given for this run (e.g. API Received in column W).
    $typed = @($payload.values)
    if ($typed.Count) {
        $main = $book.Worksheets.Item('Main Report')
        foreach ($item in $typed) {
            if ($null -ne $item -and $item.cell) { $main.Range([string]$item.cell).Value2 = $item.value }
        }
    }
    ConvertTo-Json -InputObject $fixes.ToArray() -Depth 3 -Compress | Set-Content -LiteralPath ($Output + '.fixes.json') -Encoding UTF8

    # Show every row: a filter saved in the previous report (e.g. Requirement not blank)
    # would otherwise hide most parties. The filter buttons stay.
    foreach ($sheet in $book.Worksheets) {
        try { if ($sheet.FilterMode) { $sheet.ShowAllData() } } catch { }
    }
    $excel.CalculateFull()
    # Save with automatic calculation, or Excel opens the report in Manual mode
    # and crosses out every figure as out of date.
    $excel.Calculation = -4105
    $book.SaveAs($Output, 52)
    [Console]::WriteLine('CUTOFF_REPORT_OK')
}
catch {
    $message = $_.Exception.Message
    if ($message.StartsWith('REPORT_INPUT: ')) { [Console]::WriteLine($message) }
    throw
}
finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch {}
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    }
}
