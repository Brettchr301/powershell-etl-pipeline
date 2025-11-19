function Read-CSVSource {
    <#
    .SYNOPSIS
        Reads a CSV file with automatic encoding/delimiter detection and returns standardized objects.

    .DESCRIPTION
        Handles the common annoyances of CSV files from external feeds: BOM characters, trailing commas,
        headers not on row 1, different delimiters, weird encodings. Validates that expected columns
        are present after reading.

    .PARAMETER Path
        Path to the CSV file.

    .PARAMETER Delimiter
        Column delimiter. Auto-detected if not specified (checks tab, pipe, comma).

    .PARAMETER HeaderRow
        Row number containing headers. Default is 1. Set to 2+ if the file has title rows above the headers.

    .PARAMETER Encoding
        File encoding. Auto-detected if not specified.

    .PARAMETER ExpectedColumns
        Array of column names that must exist in the file. Throws if any are missing.

    .EXAMPLE
        $data = Read-CSVSource -Path "C:\feeds\trades_20240131.csv" -HeaderRow 2 -ExpectedColumns @("TradeDate","CUSIP","Quantity")
    #>

    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [string]$Delimiter,

        [int]$HeaderRow = 1,

        [string]$Encoding,

        [string[]]$ExpectedColumns
    )

    if (-not (Test-Path $Path)) {
        throw "CSV file not found: $Path"
    }

    # Read raw content first so we can handle BOM and detect things
    $rawBytes = [System.IO.File]::ReadAllBytes($Path)

    # Detect and strip BOM
    $detectedEncoding = "UTF8"
    if ($rawBytes.Length -ge 3 -and $rawBytes[0] -eq 0xEF -and $rawBytes[1] -eq 0xBB -and $rawBytes[2] -eq 0xBF) {
        $detectedEncoding = "UTF8"
        $rawBytes = $rawBytes[3..($rawBytes.Length - 1)]
    } elseif ($rawBytes.Length -ge 2 -and $rawBytes[0] -eq 0xFF -and $rawBytes[1] -eq 0xFE) {
        $detectedEncoding = "Unicode"
    } elseif ($rawBytes.Length -ge 2 -and $rawBytes[0] -eq 0xFE -and $rawBytes[1] -eq 0xFF) {
        $detectedEncoding = "BigEndianUnicode"
    }

    if ($Encoding) { $detectedEncoding = $Encoding }

    $enc = [System.Text.Encoding]::GetEncoding($detectedEncoding)
    $content = $enc.GetString($rawBytes)
    $lines = $content -split "`r?`n" | Where-Object { $_.Trim() -ne "" }

    if ($lines.Count -lt $HeaderRow) {
        throw "File has fewer lines ($($lines.Count)) than the specified header row ($HeaderRow)"
    }

    # Auto-detect delimiter if not provided
    if (-not $Delimiter) {
        $headerLine = $lines[$HeaderRow - 1]
        $tabCount = ($headerLine -split "`t").Count - 1
        $pipeCount = ($headerLine -split '\|').Count - 1
        $commaCount = ($headerLine -split ',').Count - 1

        if ($tabCount -ge $pipeCount -and $tabCount -ge $commaCount -and $tabCount -gt 0) {
            $Delimiter = "`t"
        } elseif ($pipeCount -ge $commaCount -and $pipeCount -gt 0) {
            $Delimiter = "|"
        } else {
            $Delimiter = ","
        }
    }

    # Skip lines before header, grab header
    $headerLine = $lines[$HeaderRow - 1]
    $headers = $headerLine -split [regex]::Escape($Delimiter) | ForEach-Object { $_.Trim().Trim('"') }

    # Remove trailing empty headers (from trailing commas)
    $headers = $headers.ForEach({ $_.Trim() }) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }

    # Validate expected columns
    if ($ExpectedColumns) {
        $missing = $ExpectedColumns | Where-Object { $_ -notin $headers }
        if ($missing) {
            throw "Missing expected columns: $($missing -join ', '). Found columns: $($headers -join ', ')"
        }
    }

    # Parse data rows
    $dataLines = $lines[$HeaderRow..($lines.Count - 1)]
    $results = @()

    foreach ($line in $dataLines) {
        # Skip blank lines
        if ([string]::IsNullOrWhiteSpace($line)) { continue }

        # Handle trailing commas - just split and trim to header count
        $values = $line -split [regex]::Escape($Delimiter)

        $obj = [ordered]@{}
        for ($i = 0; $i -lt $headers.Count; $i++) {
            $val = ""
            if ($i -lt $values.Count) {
                $val = $values[$i].Trim().Trim('"')
            }
            $obj[$headers[$i]] = $val
        }

        $results += [PSCustomObject]$obj
    }

    return $results
}
