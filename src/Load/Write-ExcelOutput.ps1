function Write-ExcelOutput {
    <#
    .SYNOPSIS
        Writes data to a formatted Excel workbook using ImportExcel module.

    .DESCRIPTION
        Creates or updates an Excel workbook with formatted data. Supports append or overwrite modes,
        auto-creates sheets and tables, applies basic formatting. Falls back to CSV if ImportExcel
        is not available.

    .PARAMETER Data
        Array of PSCustomObjects to write.

    .PARAMETER Path
        Output file path (.xlsx).

    .PARAMETER SheetName
        Worksheet name. Default is "Data".

    .PARAMETER Mode
        "Overwrite" replaces existing data, "Append" adds rows to existing sheet. Default is Overwrite.

    .PARAMETER TableName
        If specified, formats the data as an Excel table with this name.

    .PARAMETER AutoSize
        Auto-fit column widths. Default is true.

    .PARAMETER FreezeTopRow
        Freeze the header row. Default is true.

    .EXAMPLE
        Write-ExcelOutput -Data $results -Path "C:\output\positions_20240131.xlsx" -SheetName "Holdings" -TableName "tblHoldings"
    #>

    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [object[]]$Data,

        [Parameter(Mandatory)]
        [string]$Path,

        [string]$SheetName = "Data",

        [ValidateSet("Overwrite", "Append")]
        [string]$Mode = "Overwrite",

        [string]$TableName,

        [bool]$AutoSize = $true,

        [bool]$FreezeTopRow = $true
    )

    # Make sure output directory exists
    $dir = Split-Path $Path -Parent
    if ($dir -and -not (Test-Path $dir)) {
        New-Item -Path $dir -ItemType Directory -Force | Out-Null
    }

    # Check for ImportExcel
    $hasImportExcel = Get-Module -ListAvailable -Name ImportExcel
    if (-not $hasImportExcel) {
        Write-Warning "ImportExcel module not installed. Falling back to CSV output."
        $csvPath = [System.IO.Path]::ChangeExtension($Path, ".csv")
        $Data | Export-Csv -Path $csvPath -NoTypeInformation -Encoding UTF8
        Write-Warning "Data written to $csvPath instead of Excel"
        return
    }

    Import-Module ImportExcel

    # Build the Export-Excel parameters
    $xlParams = @{
        Path          = $Path
        WorksheetName = $SheetName
        AutoFilter    = $true
    }

    if ($AutoSize) { $xlParams.AutoSize = $true }
    if ($FreezeTopRow) { $xlParams.FreezeTopRow = $true }

    if ($TableName) {
        $xlParams.TableName = $TableName
        $xlParams.TableStyle = "Medium2"
    }

    if ($Mode -eq "Overwrite") {
        # If file exists and we're overwriting, clear the sheet first
        if (Test-Path $Path) {
            $xlParams.ClearSheet = $true
        }
    } elseif ($Mode -eq "Append") {
        if (Test-Path $Path) {
            $xlParams.Append = $true
        }
        # Don't use TableName with Append - it causes issues
        $xlParams.Remove("TableName")
        $xlParams.Remove("TableStyle")
    }

    $Data | Export-Excel @xlParams

    # Apply some extra formatting if we just created/overwrote the file
    if ($Mode -eq "Overwrite") {
        try {
            $pkg = Open-ExcelPackage -Path $Path
            $ws = $pkg.Workbook.Worksheets[$SheetName]

            if ($ws) {
                # Bold header row
                $headerRange = $ws.Cells["1:1"]
                $headerRange.Style.Font.Bold = $true

                # Number format for columns that look like amounts
                $colCount = $ws.Dimension.Columns
                for ($c = 1; $c -le $colCount; $c++) {
                    $headerText = $ws.Cells[1, $c].Text
                    if ($headerText -match '(Amount|Price|Balance|Total|Value|Cost|Market|NAV|PnL|Notional)') {
                        $dataRange = $ws.Cells[2, $c, $ws.Dimension.Rows, $c]
                        $dataRange.Style.Numberformat.Format = "#,##0.00"
                    }
                    # Date format
                    if ($headerText -match '(Date|DT$|Maturity|Settle|Trade)') {
                        $dataRange = $ws.Cells[2, $c, $ws.Dimension.Rows, $c]
                        $dataRange.Style.Numberformat.Format = "yyyy-mm-dd"
                    }
                }
            }

            Close-ExcelPackage $pkg
        } catch {
            Write-Warning "Excel formatting pass failed (data was still written): $_"
        }
    }

    Write-Verbose "Wrote $($Data.Count) rows to $Path [$SheetName]"
}
