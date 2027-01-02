param(
    [Parameter(Mandatory=$true)][string]$Previous,
    [Parameter(Mandatory=$true)][string]$Data,
    [Parameter(Mandatory=$true)][string]$Output,
    [switch]$Reduce,
    [string]$MainOnly = ''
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

# Smaller file: these tabs hold helper formulas down to Excel's last row (1,048,576),
# far below the data. Rows after $KeepRows are removed only when no data is there.
$KeepRows = 10000
$ReduceTabs = @('Bank_today', 'Mrobotic Today', 'Real Robo Today', 'Real Robo Yesterday')

function Main-Figures($Book) {
    # The leading comma keeps the two-dimensional array in one piece.
    return ,$Book.Worksheets.Item('Main Report').Range('A1:CZ885').Value2
}

function Same-Figures($Before, $After) {
    $old = @($Before); $new = @($After)
    if ($old.Count -ne $new.Count) { return $false }
    for ($i = 0; $i -lt $old.Count; $i++) {
        $a = $old[$i]; $b = $new[$i]
        if ($a -is [double] -and $b -is [double]) {
            if ([Math]::Abs($a - $b) -gt 0.000001) { return $false }
        } elseif ("$a" -cne "$b") { return $false }
    }
    return $true
}

function Reduce-Size($Excel, $Book) {
    # Returns '' when the workbook was reduced and checked, else why it must stay full size.
    $tabs = @()
    foreach ($name in $ReduceTabs) {
        $sheet = $null
        try { $sheet = $Book.Worksheets.Item($name) } catch { continue }
        # With a filter on, Excel would delete only the visible rows.
        if ($sheet.FilterMode) { $sheet.ShowAllData() | Out-Null }
        if ($sheet.ProtectContents) { return "$name is protected" }
        $used = $sheet.UsedRange
        if ($used.Row + $used.Rows.Count - 1 -le $KeepRows) { continue }
        $below = $sheet.Range("$($KeepRows + 1):$($sheet.Rows.Count)")
        $filled = [double]$Excel.WorksheetFunction.CountA($below)
        $formulas = 0
        # SpecialCells raises an error when there are no formulas; any filled cell then counts as data.
        try { $formulas = [double]$below.SpecialCells(-4123).CountLarge } catch { }
        if ($filled -ne $formulas) { return "$name has data below row $KeepRows" }
        $tabs += $sheet
    }
    if (-not $tabs.Count) { return '' }
    $Excel.CalculateFull()
    $before = Main-Figures $Book
    foreach ($sheet in $tabs) {
        $address = "$($KeepRows + 1):$($sheet.Rows.Count)"
        $sheet.Range($address).Clear() | Out-Null
        $sheet.Range($address).Delete() | Out-Null
        # These tabs hide unused rows by default; visible blank rows would all be saved in the file.
        $sheet.Range($address).EntireRow.Hidden = $true
    }
    $Excel.CalculateFull()
    if (-not (Same-Figures $before (Main-Figures $Book))) { return 'the Main Report figures changed' }
    return ''
}

function Save-MainOnly($Excel, $Book, [string]$Path) {
    # Turns the (already saved) workbook into the Main Report tab alone and saves it as a second file.
    # Returns '' when it was saved, else why it was not.
    $main = $Book.Worksheets.Item('Main Report')
    $errors = @{ -2146826288 = '#NULL!'; -2146826281 = '#DIV/0!'; -2146826273 = '#VALUE!'; -2146826265 = '#REF!'
                 -2146826259 = '#NAME?'; -2146826252 = '#NUM!'; -2146826246 = '#N/A' }
    $Excel.Calculation = -4135
    if ($main.ProtectContents) { return 'the Main Report tab is protected' }
    $used = $main.UsedRange
    $rows = $used.Row + $used.Rows.Count - 1
    $last = $main.Cells.Find('*', $main.Cells.Item(1, 1), -4123, 2, 2, 2)   # last filled column
    $columns = [Math]::Max([int]$last.Column, 2)
    $area = $main.Range($main.Cells.Item(1, 1), $main.Cells.Item($rows, $columns))
    $before = $area.Value2
    $formulas = $area.Formula
    for ($r = 1; $r -le $rows; $r++) {
        for ($c = 1; $c -le $columns; $c++) {
            $formula = $formulas[$r, $c]
            if (-not ($formula -is [string]) -or -not $formula.StartsWith('=')) { continue }
            # Formulas that read another tab become their result; all others stay live.
            if (-not $formula.Replace('#REF!', '').Contains('!')) { continue }
            $value = $before[$r, $c]
            $cell = $main.Cells.Item($r, $c)
            if (-not $cell.HasFormula) { continue }
            if ($value -is [int]) {
                if (-not $errors.ContainsKey($value)) { return "the error in $($cell.Address($false, $false)) is not known" }
                $cell.Value2 = $errors[$value]
            } elseif ($value -is [string]) { $cell.Value2 = "'" + $value }
            else { $cell.Value2 = $value }
        }
    }
    # Blank formatted cells out to Excel's last column only add size.
    $filter = ''
    if ($main.AutoFilterMode) {
        $range = $main.AutoFilter.Range
        $filter = "$($range.Row):$($range.Row + $range.Rows.Count - 1)"
        $main.AutoFilterMode = $false
    }
    $main.Range($main.Cells.Item(1, $columns + 1), $main.Cells.Item(1, $main.Columns.Count)).EntireColumn.Delete() | Out-Null
    if ($filter) {
        $first, $end = $filter.Split(':')
        $main.Range($main.Cells.Item([int]$first, 1), $main.Cells.Item([int]$end, $columns)).AutoFilter() | Out-Null
    }
    $main.Activate() | Out-Null
    for ($i = $Book.Sheets.Count; $i -ge 1; $i--) {
        $sheet = $Book.Sheets.Item($i)
        if ($sheet.Name -ne 'Main Report') { $sheet.Visible = -1; $sheet.Delete() | Out-Null }
    }
    if ($Book.Sheets.Count -ne 1) { return 'the other tabs could not be removed' }
    $Excel.CalculateFull()
    if (-not (Same-Figures $before $main.Range($main.Cells.Item(1, 1), $main.Cells.Item($rows, $columns)).Value2)) {
        return 'its figures did not match the full report'
    }
    $Excel.Calculation = -4105
    $Book.SaveAs($Path, 51)
    return ''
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
    if ($Reduce) {
        # Done before the new data goes in, so new rows are never part of it.
        $reason = ''
        try { $reason = Reduce-Size $excel $book } catch { $reason = "Excel could not reduce it: $($_.Exception.Message)" }
        if ($reason) {
            # Start again from the untouched previous report: the full-size report is made instead.
            $book.Close($false)
            $book = $excel.Workbooks.Open($Previous, 0, $true)
            $excel.Calculation = -4135
        }
        ConvertTo-Json -InputObject @{ reduced = (-not $reason); reason = [string]$reason } -Compress |
            Set-Content -LiteralPath ($Output + '.size.json') -Encoding UTF8
    }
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
    if ($MainOnly) {
        # The full report is saved already: a problem here never affects it.
        $reason = ''
        try { $reason = [string](Save-MainOnly $excel $book $MainOnly) } catch { $reason = "Excel could not make it: $($_.Exception.Message)" }
        if ($reason) { Remove-Item -LiteralPath $MainOnly -ErrorAction SilentlyContinue }
        ConvertTo-Json -InputObject @{ reason = $reason } -Compress | Set-Content -LiteralPath ($Output + '.main.json') -Encoding UTF8
    }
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
