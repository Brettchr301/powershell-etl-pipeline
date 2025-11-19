function Read-ExcelSource {
    <#
    .SYNOPSIS
        Reads data from an Excel workbook, handling common formatting issues.

    .DESCRIPTION
        Reads Excel files using ImportExcel module if available, falls back to COM automation.
        Handles data starting on rows other than 1, detects and skips footer/summary rows,
        and converts Excel serial dates to proper DateTime objects.

    .PARAMETER Path
        Path to the Excel file (.xlsx or .xls).

    .PARAMETER SheetName
        Name of the worksheet to read. Defaults to the first sheet.

    .PARAMETER StartRow
        Row number where data begins (including headers). Default is 1.

    .PARAMETER HeaderRow
        Row number containing column headers, relative to StartRow. Usually 1.

    .PARAMETER EndRow
        Last row to read. Auto-detected if not specified.

    .PARAMETER SkipFooterRows
        Number of footer/summary rows to skip at the bottom.

    .EXAMPLE
        $data = Read-ExcelSource -Path "C:\feeds\positions.xlsx" -SheetName "Holdings" -StartRow 3
    #>

    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [string]$SheetName,

        [int]$StartRow = 1,

        [int]$HeaderRow = 1,

        [int]$EndRow = 0,

        [int]$SkipFooterRows = 0
    )

    if (-not (Test-Path $Path)) {
        throw "Excel file not found: $Path"
    }

    # Try ImportExcel module first - much faster and no Excel dependency
    $useImportExcel = Get-Module -ListAvailable -Name ImportExcel

    if ($useImportExcel) {
        return Read-ExcelWithImportExcel -Path $Path -SheetName $SheetName -StartRow $StartRow -HeaderRow $HeaderRow -EndRow $EndRow -SkipFooterRows $SkipFooterRows
    } else {
        Write-Warning "ImportExcel module not found, falling back to COM. Consider: Install-Module ImportExcel -Scope CurrentUser"
        return Read-ExcelWithCOM -Path $Path -SheetName $SheetName -StartRow $StartRow -HeaderRow $HeaderRow -EndRow $EndRow -SkipFooterRows $SkipFooterRows
    }
}

function Read-ExcelWithImportExcel {
    param($Path, $SheetName, $StartRow, $HeaderRow, $EndRow, $SkipFooterRows)

    $params = @{
        Path             = $Path
        StartRow         = $StartRow
    }
    if ($SheetName) { $params.WorksheetName = $SheetName }

    $raw = Import-Excel @params

    # Skip footer rows if specified
    if ($SkipFooterRows -gt 0 -and $raw.Count -gt $SkipFooterRows) {
        $raw = $raw[0..($raw.Count - 1 - $SkipFooterRows)]
    }

    # Detect and skip rows that look like footers/totals (all-blank or starts with "Total")
    $cleaned = @()
    foreach ($row in $raw) {
        $props = $row.PSObject.Properties
        $allBlank = $true
        $isFooter = $false

        foreach ($p in $props) {
            if (-not [string]::IsNullOrWhiteSpace($p.Value)) {
                $allBlank = $false
            }
            # Catch common footer patterns
            if ($p.Value -is [string] -and $p.Value -match '^\s*(Total|Grand Total|Subtotal|Page \d|Report Generated)') {
                $isFooter = $true
            }
        }

        if (-not $allBlank -and -not $isFooter) {
            # Fix Excel serial dates
            foreach ($p in $row.PSObject.Properties) {
                $p.Value = Convert-ExcelSerialDate $p.Value
            }
            $cleaned += $row
        }
    }

    return $cleaned
}

function Read-ExcelWithCOM {
    param($Path, $SheetName, $StartRow, $HeaderRow, $EndRow, $SkipFooterRows)

    $excel = $null
    $workbook = $null

    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false

        $workbook = $excel.Workbooks.Open((Resolve-Path $Path).Path)

        if ($SheetName) {
            $sheet = $workbook.Sheets | Where-Object { $_.Name -eq $SheetName }
            if (-not $sheet) { throw "Sheet '$SheetName' not found in workbook" }
        } else {
            $sheet = $workbook.Sheets.Item(1)
        }

        $usedRange = $sheet.UsedRange
        $totalRows = $usedRange.Rows.Count
        $totalCols = $usedRange.Columns.Count

        # Get the actual start based on UsedRange offset
        $rangeStartRow = $usedRange.Row
        $rangeStartCol = $usedRange.Column

        # Read headers
        $actualHeaderRow = $rangeStartRow + $StartRow - 1 + $HeaderRow - 1
        $headers = @()
        for ($c = $rangeStartCol; $c -lt $rangeStartCol + $totalCols; $c++) {
            $val = $sheet.Cells.Item($actualHeaderRow, $c).Text
            if ([string]::IsNullOrWhiteSpace($val)) { $val = "Column$c" }
            $headers += $val.Trim()
        }

        # Determine data range
        $dataStartRow = $actualHeaderRow + 1
        $dataEndRow = if ($EndRow -gt 0) { $rangeStartRow + $EndRow - 1 } else { $rangeStartRow + $totalRows - 1 }
        if ($SkipFooterRows -gt 0) { $dataEndRow -= $SkipFooterRows }

        $results = @()
        for ($r = $dataStartRow; $r -le $dataEndRow; $r++) {
            $obj = [ordered]@{}
            $allBlank = $true

            for ($c = 0; $c -lt $headers.Count; $c++) {
                $cell = $sheet.Cells.Item($r, $rangeStartCol + $c)
                $val = $cell.Value2 # Value2 gives raw values (serial dates as numbers)

                if (-not [string]::IsNullOrWhiteSpace($val)) { $allBlank = $false }

                $val = Convert-ExcelSerialDate $val
                $obj[$headers[$c]] = $val
            }

            if (-not $allBlank) {
                $results += [PSCustomObject]$obj
            }
        }

        return $results
    } finally {
        if ($workbook) {
            $workbook.Close($false)
            [System.Runtime.Interopservices.Marshal]::ReleaseComObject($workbook) | Out-Null
        }
        if ($excel) {
            $excel.Quit()
            [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
        }
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
}

function Convert-ExcelSerialDate {
    # Excel stores dates as serial numbers (days since 1900-01-01 with the Lotus 1-2-3 bug)
    # If a value is a number between ~25000 and ~55000 it's probably a date in the 1968-2050 range
    # This is a heuristic - not every number in that range is a date
    param($Value)

    if ($Value -is [double] -and $Value -gt 25000 -and $Value -lt 55000) {
        # Check if it's a round-ish number (dates are usually whole numbers or have .0 fractional part for datetime)
        $fractional = $Value - [math]::Floor($Value)
        if ($fractional -lt 0.0001 -or $fractional -gt 0.9999) {
            try {
                return [datetime]::FromOADate($Value)
            } catch {
                return $Value
            }
        }
    }
    return $Value
}
