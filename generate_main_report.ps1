param(
    [Parameter(Mandatory=$true)][string]$Reference,
    [Parameter(Mandatory=$true)][string]$Mrobo,
    [Parameter(Mandatory=$true)][string]$RealRobo,
    [Parameter(Mandatory=$true)][string]$Output,
    [string]$BusinessDate,
    [string]$PaymentOverlay,
    [string]$BankTodayData,
    [switch]$AllowPartialBankPreview
)
$ErrorActionPreference = 'Stop'
$excel = $null
$referenceBook = $null
$mroboBook = $null
$realBook = $null
$starter = $null
$outputBook = $null

function Read-BusinessDay($Value) {
    if ($Value -is [double] -and $Value -ge 30000 -and $Value -le 90000) {
        return [long][Math]::Floor($Value)
    }
    if ($Value -is [string]) {
        $result = [datetime]::MinValue
        $formats = [string[]]@('d-M-yyyy','d/M/yyyy','d-M-yy','d/M/yy','yyyy-MM-dd','d MMM yyyy',
                              'd-M-yyyy H:mm:ss','d/M/yyyy H:mm:ss','yyyy-MM-dd HH:mm:ss')
        if ([datetime]::TryParseExact($Value.Trim(), $formats, [Globalization.CultureInfo]::InvariantCulture,
                [Globalization.DateTimeStyles]::None, [ref]$result)) {
            return [long]$result.Date.ToOADate()
        }
    }
    return $null
}

function Get-InputExtent($Sheet, $DateColumn, $Title, $Limit) {
    # Some exports fill unused rows with empty strings. Scan the supported
    # report range and retain the last row with an actual business date.
    $lastUsed = $Sheet.Cells.Item($Sheet.Rows.Count, $DateColumn).End(-4162).Row
    if ($lastUsed -lt 2) { throw "$Title has no dated data rows." }
    if ($lastUsed -gt $Limit -and $null -ne (Read-BusinessDay ($Sheet.Cells.Item($lastUsed, $DateColumn).Value2))) {
        throw "$Title exceeds the supported provider row range."
    }
    $bound = [Math]::Min($lastUsed, $Limit)
    $values = $Sheet.Range($Sheet.Cells.Item(2, $DateColumn), $Sheet.Cells.Item($bound, $DateColumn)).Value2
    $days = [System.Collections.Generic.HashSet[long]]::new()
    $dataRows = [System.Collections.Generic.List[int]]::new()
    $last = 1
    $row = 1
    foreach ($value in $values) {
        $row++
        if ($null -eq $value -or [string]::IsNullOrWhiteSpace([string]$value) -or
            ([string]$value).Trim() -match '^(?:grand )?totals?$') { continue }
        $day = Read-BusinessDay $value
        if ($null -eq $day) {
            throw "$Title has a non-date value in the date column."
        }
        [void]$days.Add($day)
        $dataRows.Add($row)
        $last = $row
    }
    if ($days.Count -ne 1) { throw "$Title must contain exactly one business date." }
    return @{ Row = [int]$last; Rows = $dataRows; Day = ($days | Select-Object -First 1) }
}

function Normalize-Header($Value) {
    return ([string]$Value).Trim().ToLowerInvariant() -replace '[^a-z0-9]', ''
}

function Get-ColumnMap($Source, $Headers, $Required, $Aliases, $Title) {
    $last = $Source.Cells.Item(1, $Source.Columns.Count).End(-4159).Column
    $found = @{}
    for ($i = 1; $i -le $last; $i++) {
        $key = Normalize-Header ($Source.Cells.Item(1, $i).Value2)
        if ($key) {
            if (-not $found.ContainsKey($key)) { $found[$key] = @() }
            $found[$key] += $i
        }
    }
    $columns = @{}
    for ($i = 1; $i -le $Headers.Count; $i++) {
        $name = $Headers[$i - 1]
        $canonical = Normalize-Header $name
        if ($found.ContainsKey($canonical)) {
            $matches = $found[$canonical]
        } else {
            $options = @($Aliases[$name])
            $matches = @(
                foreach ($option in $options) {
                    $key = Normalize-Header $option
                    if ($key -and $found.ContainsKey($key)) { $found[$key] }
                }
            ) | Sort-Object -Unique
        }
        if (@($matches).Count -eq 1) {
            $columns[$i] = [int](@($matches)[0])
        } elseif ($Required -contains $name) {
            if (@($matches).Count -gt 1) { throw "$Title has more than one column for '$name'." }
            throw "$Title is missing the required '$name' column."
        }
    }
    return $columns
}

function Replace-Input($Source, $Target, $SourceExtent, $TargetExtent, $Columns, $Width) {
    $formula = $Target.Cells.Item(2, $Width + 1).FormulaR1C1
    if ($formula -isnot [string] -or -not $formula.StartsWith('=')) {
        throw 'The Daily Stock Report reference is missing a provider purchase formula.'
    }
    $last = [Math]::Max($SourceExtent.Row, $TargetExtent.Row)
    $Target.Range($Target.Cells.Item(2, 1), $Target.Cells.Item($last, $Width + 1)).ClearContents()
    $lastSourceColumn = ($Columns.Values | Measure-Object -Maximum).Maximum
    $incoming = $Source.Range($Source.Cells.Item(2, 1), $Source.Cells.Item($SourceExtent.Row, $lastSourceColumn)).Value2
    $count = $SourceExtent.Rows.Count
    $values = New-Object 'object[,]' $count, $Width
    foreach ($col in $Columns.Keys) {
        for ($i = 0; $i -lt $count; $i++) {
            $value = $incoming[($SourceExtent.Rows[$i] - 1), $Columns[$col]]
            if ($value -is [string] -and $value -match "^[=+@'-]") {
                $value = "'" + $value
            }
            $values[$i, ($col - 1)] = $value
        }
    }
    $Target.Range($Target.Cells.Item(2, 1), $Target.Cells.Item(($count + 1), $Width)).Value2 = $values
    if ($Target.Cells.Item(2, 4).Value2 -ne $Source.Cells.Item($SourceExtent.Rows[0], $Columns[4]).Value2) {
        throw 'Excel did not copy the uploaded provider data correctly.'
    }
    $helper = $Target.Range($Target.Cells.Item(2, $Width + 1), $Target.Cells.Item(($count + 1), $Width + 1))
    $helper.FormulaR1C1 = $formula
    $helper.Calculate()
}

function Set-ReportValue($Cell, $Value) {
    try {
        $Cell.Value2 = $Value
    } catch [System.InvalidCastException] {
        if ($Value -isnot [double]) { throw }
        $Cell.Formula = $Value.ToString('R', [Globalization.CultureInfo]::InvariantCulture)
    }
}

function Update-PaymentDetails($Sheet, $Path, [bool]$FreshPayments) {
    $payload = ConvertFrom-Json -InputObject (Get-Content -LiteralPath $Path -Raw -Encoding UTF8)
    $updates = @($payload)
    $partyRows = @{}
    # Main Report payment formulas search Payment Details through row 398.
    $partyNames = $Sheet.Range('F4:F398').Value2
    for ($row = 4; $row -le 398; $row++) {
        $party = ([string]$partyNames[($row - 3), 1]).Trim()
        # VLOOKUP uses the first occurrence of a party name.
        if ($party -and -not $partyRows.ContainsKey($party)) { $partyRows[$party] = $row }
    }
    $unmatched = @($updates | Where-Object { -not $partyRows.ContainsKey($_.Party) }).Count
    if ($unmatched) {
        throw "Bank Payment Details has $unmatched parties missing from the reference workbook."
    }
    if ($FreshPayments) {
        [void]$Sheet.Range('H4:K398').ClearContents()
    }
    $columns = @{ ICICI = 8; HDFC = 9; IDFC = 10 }
    $totals = @{}
    foreach ($entry in $updates) {
        $row = $partyRows[$entry.Party]
        foreach ($bank in $columns.Keys) {
            $value = $entry.PSObject.Properties[$bank]
            if ($null -eq $value) { continue }
            $amount = [double]::Parse([string]$value.Value, [Globalization.CultureInfo]::InvariantCulture)
            $cell = $Sheet.Cells.Item($row, $columns[$bank])
            Set-ReportValue $cell $amount
            if ([Math]::Abs([double]$cell.Value2 - $amount) -gt 0.000001) {
                throw 'Bank Payment Details did not retain an updated payment amount.'
            }
        }
        # The workbook's Total Payment Today is SUM(H:J). Store that total
        # in this temporary copy before Main Report performs its lookup.
        $total = 0.0
        for ($column = 8; $column -le 10; $column++) {
            $value = $Sheet.Cells.Item($row, $column).Value2
            if ($value -is [int] -and $value -ge -2146826288 -and $value -le -2146826200) {
                throw 'Bank Payment Details contains an Excel error in an existing payment amount.'
            }
            if ($value -is [double] -or $value -is [int]) { $total += $value }
        }
        Set-ReportValue ($Sheet.Cells.Item($row, 11)) $total
        if ([Math]::Abs([double]$Sheet.Cells.Item($row, 11).Value2 - $total) -gt 0.000001) {
            throw 'Bank Payment Details did not retain the updated bank total.'
        }
        $totals[$entry.Party] = $total
    }
    return $totals
}

function Import-BankToday($Sheet, $Path) {
    $blocks = ConvertFrom-Json -InputObject (Get-Content -LiteralPath $Path -Raw -Encoding UTF8)
    foreach ($block in $blocks.PSObject.Properties) {
        $range = $Sheet.Range($block.Name)
        $rows = $block.Value
        $height = $range.Rows.Count
        $width = $range.Columns.Count
        $values = New-Object 'object[,]' $height, $width
        for ($i = 0; $i -lt $height; $i++) {
            for ($j = 0; $j -lt $width; $j++) {
                $value = $rows[$i][$j]
                if ($value -is [string]) { $value = "'" + $value }
                elseif ($value -is [pscustomobject]) { $value = '=NA()' }
                elseif ($value -is [ValueType] -and $value -isnot [bool]) { $value = [double]$value }
                $values[$i, $j] = $value
            }
        }
        $range.Formula = $values
        $range.Calculate()
    }
}

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AskToUpdateLinks = $false
    $excel.EnableEvents = $false
    $excel.AutomationSecurity = 3
    $starter = $excel.Workbooks.Add()
    $excel.Calculation = -4135
    $referenceBook = $excel.Workbooks.Open($Reference, 0, $true)
    $mt = $referenceBook.Worksheets.Item('Mrobotic Today')
    $rt = $referenceBook.Worksheets.Item('Real Robo Today')
    $mb = Get-InputExtent $mt 7 'MROBO reference' 4901
    $rb = Get-InputExtent $rt 1 'RealROBO reference' 50000
    $mroboBook = $excel.Workbooks.Open($Mrobo, 0, $true)
    $realBook = $excel.Workbooks.Open($RealRobo, 0, $true)
    if ($mroboBook.Worksheets.Count -ne 1 -or $realBook.Worksheets.Count -ne 1) {
        throw 'Each provider input must contain one worksheet.'
    }
    $m = $mroboBook.Worksheets.Item(1)
    $r = $realBook.Worksheets.Item(1)
    $mHeaders = @('Lapu Id','Company','Lapu no','Desc','Rc Limit','Count Limit','Date','Open Bal','Purchase Bal','Total Amount','Total Roffer','Close Bal')
    $rHeaders = @('Date','lapu_id','Lapu no','desc','operator_id','operator_name','count','opening_balance','purchase','incentive','total_amount','total_offer','closing_balance')
    $mCols = Get-ColumnMap $m $mHeaders @('Date','Desc','Open Bal','Total Amount','Total Roffer','Close Bal') @{
        'Desc' = @('Description'); 'Open Bal' = @('Opening Balance', 'Open Balance')
        'Close Bal' = @('Closing Balance', 'Close Balance'); 'Total Roffer' = @('Total Offer')
    } 'MROBO'
    $rCols = Get-ColumnMap $r $rHeaders @('Date','desc','opening_balance','incentive','total_amount','total_offer','closing_balance') @{
        'desc' = @('Description'); 'opening_balance' = @('Open Bal', 'Open Balance')
        'closing_balance' = @('Close Bal', 'Close Balance')
    } 'RealROBO'
    $mi = Get-InputExtent $m $mCols[7] 'MROBO upload' 4901
    $ri = Get-InputExtent $r $rCols[1] 'RealROBO upload' 50000
    if ($mi.Day -ne $ri.Day) {
        throw 'The uploads cover different business dates.'
    }
    if ($BusinessDate -and [datetime]::FromOADate($mi.Day).ToString('yyyy-MM-dd') -ne $BusinessDate) {
        $inputDay = [datetime]::FromOADate($mi.Day).ToString('yyyy-MM-dd')
        throw "The provider files contain $inputDay records. Select that business date."
    }
    $providerOnly = $mi.Day -ne $mb.Day -or $mi.Day -ne $rb.Day
    $partialBank = $providerOnly -and ($BankTodayData -or ($PaymentOverlay -and $AllowPartialBankPreview))
    if ($providerOnly -and $PaymentOverlay -and -not $partialBank) {
        throw "Bank payments require a Daily Stock Report reference for $BusinessDate to supply that day's balances and billing entries."
    }
    Replace-Input $m $mt $mi $mb $mCols 12
    Replace-Input $r $rt $ri $rb $rCols 13
    $mroboBook.Close($false)
    $mroboBook = $null
    $realBook.Close($false)
    $realBook = $null
    if ($PaymentOverlay) {
        $paymentTotals = Update-PaymentDetails ($referenceBook.Worksheets.Item('Payment Details')) $PaymentOverlay $partialBank
    }
    if ($BankTodayData) {
        Import-BankToday ($referenceBook.Worksheets.Item('Bank_today')) $BankTodayData
        $referenceBook.Worksheets.Item('Payment Details').Calculate()
    }

    $main = $referenceBook.Worksheets.Item('Main Report')
    if ($PaymentOverlay -or $BankTodayData) { $main.Range('U5:U398').Calculate() }
    $main.Calculate()
    # Keep the template layout. Freeze only populated Main Report cells before
    # copying the sheet so the download needs no links to the source workbook.
    $lastRow = [Math]::Max(205, $main.Cells.Find('*', $main.Cells.Item(1,1), -4123, 2, 1, 2).Row)
    $lastColumn = [Math]::Max(209, $main.Cells.Find('*', $main.Cells.Item(1,1), -4123, 2, 2, 2).Column)
    $block = $main.Range($main.Cells.Item(1,1), $main.Cells.Item($lastRow,$lastColumn))
    $mainValues = $block.Value2
    $providerValues = @()
    if ($providerOnly) {
        $mainFormulas = $block.Formula
        for ($row = 5; $row -le $lastRow; $row++) {
            if ([string]::IsNullOrWhiteSpace([string]($mainValues[$row, 7]))) { continue }
            foreach ($column in @(15, 18, 23)) {
                $formula = [string]($mainFormulas[$row, $column])
                if ($formula -notmatch "^=SUMIFS\('(Mrobotic Today|Real Robo Today)'!") { continue }
                $otherReferences = $formula -replace "'(Mrobotic Today|Real Robo Today|Main Report)'!", ''
                if ($otherReferences.Contains('!')) { continue }
                $value = $mainValues[$row, $column]
                if ($value -is [double]) {
                    $providerValues += @{ Row = $row; Column = $column; Value = $value }
                }
            }
        }
        if (-not $providerValues.Count) { throw 'The template did not yield provider-only values.' }
        if ($partialBank) {
            $matched = 0
            for ($row = 5; $row -le $lastRow; $row++) {
                $party = ([string]$mainValues[$row, 7]).Trim()
                if ($BankTodayData) {
                    $value = $mainValues[$row, 21]
                    if ($party -and ([string]$mainFormulas[$row, 21]) -match "^=VLOOKUP\(.*'Payment Details'!" -and
                        $value -is [double] -and $value -ne 0) {
                        $providerValues += @{ Row = $row; Column = 21; Value = $value }
                    }
                } elseif ($party -and $paymentTotals.ContainsKey($party)) {
                    $value = $mainValues[$row, 21]
                    $formula = [string]$mainFormulas[$row, 21]
                    if ($formula -notmatch "^=VLOOKUP\(.*'Payment Details'!" -or $value -isnot [double] -or
                        [Math]::Abs($value - $paymentTotals[$party]) -gt 0.000001) {
                        throw "Bank payment lookup could not be verified on Main Report row $row."
                    }
                    $providerValues += @{ Row = $row; Column = 21; Value = $value }
                    $matched++
                }
            }
            if (-not $BankTodayData -and -not $matched) { throw 'Bank payments did not match any party in the Main Report template.' }
        }
    }
    $saleCheck = $main.Range('R5')
    if ($saleCheck.Value2 -isnot [double]) {
        throw 'The recalculated sales check did not return a number.'
    }
    $formulaAreas = $block.SpecialCells(-4123).Areas
    # Use scalar writes for formula cells. Excel can leave formula cells
    # untouched on a bulk write to a filtered template range.
    for ($index = 1; $index -le $formulaAreas.Count; $index++) {
        $area = $formulaAreas.Item($index)
        $lastFormulaRow = $area.Row + $area.Rows.Count - 1
        $lastFormulaColumn = $area.Column + $area.Columns.Count - 1
        for ($row = $area.Row; $row -le $lastFormulaRow; $row++) {
            for ($column = $area.Column; $column -le $lastFormulaColumn; $column++) {
                $cell = $main.Cells.Item($row, $column)
                $value = $mainValues[$row, $column]
                if ($value -is [int] -and $value -ge -2146826288 -and $value -le -2146826200) {
                    $value = "'" + $cell.Text
                } elseif ($value -is [string] -and $value -match "^[=+@'-]") {
                    $value = "'" + $value
                }
                Set-ReportValue $cell $value
            }
        }
    }
    if ($saleCheck.HasFormula -or $saleCheck.Value2 -isnot [double]) {
        throw 'The calculated Main Report values could not be frozen for export.'
    }
    if ($providerOnly) {
        # Clear the copied figures before restoring verified values for the selected date.
        $main.Range($main.Cells.Item(5, 8), $main.Cells.Item($lastRow, $lastColumn)).ClearContents()
        $main.Range($main.Cells.Item(5, 1), $main.Cells.Item($lastRow, 1)).ClearContents()
        # A block operation on the filtered sheet can leave values in hidden
        # rows. Check the actual cells and clear any trailing values directly.
        $remaining = $block.Value2
        for ($row = 5; $row -le $lastRow; $row++) {
            if ($null -ne $remaining[$row, 1]) {
                $main.Cells.Item($row, 1).ClearContents()
            }
            for ($column = 8; $column -le $lastColumn; $column++) {
                if ($null -ne $remaining[$row, $column]) {
                    $main.Cells.Item($row, $column).ClearContents()
                }
            }
        }
        for ($row = 1; $row -le 3; $row++) {
            for ($column = 1; $column -le $lastColumn; $column++) {
                $value = $mainValues[$row, $column]
                if ($null -ne $value -and $value -notin @('Closing Stock', 'Receivable', 'Total')) {
                    $main.Cells.Item($row, $column).ClearContents()
                }
            }
        }
        foreach ($entry in $providerValues) {
            Set-ReportValue ($main.Cells.Item($entry.Row, $entry.Column)) $entry.Value
        }
        $preview = $block.Value2
        $allowed = @(2, 3, 4, 5, 6, 7, 15, 18, 23)
        if ($partialBank) { $allowed += 21 }
        for ($row = 5; $row -le $lastRow; $row++) {
            for ($column = 1; $column -le $lastColumn; $column++) {
                $value = $preview[$row, $column]
                if ($column -notin $allowed -and -not [string]::IsNullOrEmpty([string]$value)) {
                    throw 'The provider-only report still contains values outside the provider fields.'
                }
            }
        }
        if ($partialBank) {
            $paymentSource = if ($BankTodayData) { 'Bank_today payments' } else { 'matched HDFC only' }
            Set-ReportValue ($main.Cells.Item(1, 7)) "PARTIAL PREVIEW $BusinessDate - Today Amount Paid shows $paymentSource"
        }
    }
    # Remove supporting sheets from the in-memory read-only copy. Saving to
    # a new path retains Main Report's original sheet and workbook formatting.
    $main.Visible = -1
    $main.Activate()
    for ($index = $referenceBook.Sheets.Count; $index -ge 1; $index--) {
        $sheet = $referenceBook.Sheets.Item($index)
        if ($sheet.Name -ne 'Main Report') { $sheet.Delete() }
    }
    $outputBook = $referenceBook
    $referenceBook = $null
    if ($outputBook.Sheets.Count -ne 1 -or $outputBook.Sheets.Item(1).Name -ne 'Main Report') {
        throw 'The export could not be isolated to the Main Report worksheet.'
    }
    $links = $outputBook.LinkSources(1)
    if ($links) {
        foreach ($link in $links) { $outputBook.BreakLink([string]$link, 1) }
    }
    $outputBook.SaveAs($Output, 51)
    if ($partialBank) { [Console]::WriteLine('MAIN_REPORT_PARTIAL_BANK') }
    elseif ($providerOnly) { [Console]::WriteLine('MAIN_REPORT_PROVIDER_ONLY') }
    [Console]::WriteLine('MAIN_REPORT_OK')
}
catch {
    $message = $_.Exception.Message
    if ($message -match '^(MROBO|RealROBO|Each provider|The uploads|The selected|An upload|Bank)') {
        [Console]::WriteLine('REPORT_INPUT: ' + $message)
    }
    throw
}
finally {
    foreach ($book in @($outputBook, $realBook, $mroboBook, $referenceBook, $starter)) {
        if ($null -ne $book) { try { $book.Close($false) } catch {} }
    }
    if ($null -ne $excel) { $excel.Quit() }
}
