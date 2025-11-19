function ConvertTo-StandardFormat {
    <#
    .SYNOPSIS
        Maps source data columns to a standardized schema using a column mapping hashtable.

    .DESCRIPTION
        Takes an array of objects and renames/remaps properties according to the provided mapping.
        Source columns not in the mapping are dropped. Mapping values can be a simple target column
        name or a scriptblock for computed columns.

    .PARAMETER Data
        Array of PSCustomObjects to transform.

    .PARAMETER ColumnMapping
        Hashtable where keys are target column names and values are source column names.
        Example: @{ TradeDate = "TRD_DT"; CUSIP = "CUSIP_ID"; Quantity = "QTY" }

    .EXAMPLE
        $mapped = ConvertTo-StandardFormat -Data $raw -ColumnMapping @{ TradeDate = "TRD_DT"; Ticker = "SYM" }
    #>

    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [object[]]$Data,

        [Parameter(Mandatory)]
        [hashtable]$ColumnMapping
    )

    $results = @()

    foreach ($row in $Data) {
        $newObj = [ordered]@{}

        foreach ($targetCol in $ColumnMapping.Keys) {
            $sourceCol = $ColumnMapping[$targetCol]

            if ($sourceCol -is [scriptblock]) {
                # Computed column
                $newObj[$targetCol] = & $sourceCol $row
            } else {
                # Simple rename
                if ($row.PSObject.Properties.Name -contains $sourceCol) {
                    $newObj[$targetCol] = $row.$sourceCol
                } else {
                    $newObj[$targetCol] = $null
                }
            }
        }

        $results += [PSCustomObject]$newObj
    }

    return $results
}

function Convert-DateFormats {
    # Normalizes date columns to ISO 8601 (yyyy-MM-dd) format
    # Handles: MM/DD/YYYY, DD-Mon-YY, YYYYMMDD, Excel serial dates, and most other common formats
    param(
        [Parameter(Mandatory)]
        [object[]]$Data,

        [Parameter(Mandatory)]
        [string[]]$DateColumns,

        [string]$InputFormat  # optional hint if all dates share a known format
    )

    $knownFormats = @(
        "MM/dd/yyyy",
        "M/d/yyyy",
        "MM-dd-yyyy",
        "yyyy-MM-dd",
        "yyyyMMdd",
        "dd-MMM-yy",
        "dd-MMM-yyyy",
        "dd/MM/yyyy",
        "d/M/yyyy",
        "MM/dd/yy",
        "M/d/yy",
        "yyyy/MM/dd",
        "MMddyyyy"
    )

    foreach ($row in $Data) {
        foreach ($col in $DateColumns) {
            if (-not ($row.PSObject.Properties.Name -contains $col)) { continue }

            $val = $row.$col
            if ([string]::IsNullOrWhiteSpace($val)) { continue }

            # Already a DateTime
            if ($val -is [datetime]) {
                $row.$col = $val.ToString("yyyy-MM-dd")
                continue
            }

            $strVal = $val.ToString().Trim()

            # Excel serial date (number)
            if ($strVal -match '^\d{5}(\.\d+)?$') {
                $serial = [double]$strVal
                if ($serial -gt 25000 -and $serial -lt 55000) {
                    try {
                        $row.$col = ([datetime]::FromOADate($serial)).ToString("yyyy-MM-dd")
                        continue
                    } catch {}
                }
            }

            # Try specific input format first
            if ($InputFormat) {
                try {
                    $parsed = [datetime]::ParseExact($strVal, $InputFormat, [System.Globalization.CultureInfo]::InvariantCulture)
                    $row.$col = $parsed.ToString("yyyy-MM-dd")
                    continue
                } catch {}
            }

            # Try known formats
            $parsed = $null
            foreach ($fmt in $knownFormats) {
                try {
                    $parsed = [datetime]::ParseExact($strVal, $fmt, [System.Globalization.CultureInfo]::InvariantCulture)
                    break
                } catch {}
            }

            if ($parsed) {
                $row.$col = $parsed.ToString("yyyy-MM-dd")
            } else {
                # Last resort: let .NET try to figure it out
                try {
                    $parsed = [datetime]::Parse($strVal, [System.Globalization.CultureInfo]::InvariantCulture)
                    $row.$col = $parsed.ToString("yyyy-MM-dd")
                } catch {
                    Write-Warning "Could not parse date '$strVal' in column '$col'"
                }
            }
        }
    }

    return $Data
}

function Convert-AmountFormats {
    # Normalizes amount columns to decimal numbers
    # Handles: (1,234.56) parenthetical negatives, $1,234.56, EUR 1.234,56 European format, trailing minus
    param(
        [Parameter(Mandatory)]
        [object[]]$Data,

        [Parameter(Mandatory)]
        [string[]]$AmountColumns
    )

    foreach ($row in $Data) {
        foreach ($col in $AmountColumns) {
            if (-not ($row.PSObject.Properties.Name -contains $col)) { continue }

            $val = $row.$col
            if ($null -eq $val -or ($val -is [string] -and [string]::IsNullOrWhiteSpace($val))) {
                $row.$col = [decimal]0
                continue
            }

            # Already a number
            if ($val -is [decimal] -or $val -is [double] -or $val -is [int] -or $val -is [long]) {
                $row.$col = [decimal]$val
                continue
            }

            $strVal = $val.ToString().Trim()
            $isNegative = $false

            # Parenthetical negatives: (1,234.56)
            if ($strVal -match '^\((.+)\)$') {
                $strVal = $Matches[1]
                $isNegative = $true
            }

            # Trailing minus: 1,234.56-
            if ($strVal -match '^(.+)-$') {
                $strVal = $Matches[1]
                $isNegative = $true
            }

            # Leading minus
            if ($strVal.StartsWith("-")) {
                $strVal = $strVal.Substring(1)
                $isNegative = $true
            }

            # Strip currency symbols and whitespace
            $strVal = $strVal -replace '[A-Za-z$\u20AC\u00A3\u00A5\s]', ''

            # Detect European format: 1.234,56 (period as thousands, comma as decimal)
            # Heuristic: if there's a comma after the last period, it's European
            $lastComma = $strVal.LastIndexOf(',')
            $lastPeriod = $strVal.LastIndexOf('.')

            if ($lastComma -gt $lastPeriod -and $lastComma -gt 0) {
                # European: swap comma and period
                $strVal = $strVal -replace '\.', ''  # remove thousand separators
                $strVal = $strVal -replace ',', '.'   # comma becomes decimal
            } else {
                # US format: just remove commas
                $strVal = $strVal -replace ',', ''
            }

            try {
                $number = [decimal]$strVal
                if ($isNegative) { $number = -$number }
                $row.$col = $number
            } catch {
                Write-Warning "Could not parse amount '$($val)' in column '$col'"
                $row.$col = $null
            }
        }
    }

    return $Data
}

function Map-AccountCodes {
    # Maps source account codes to internal chart of accounts using a lookup file
    param(
        [Parameter(Mandatory)]
        [object[]]$Data,

        [Parameter(Mandatory)]
        [string]$SourceColumn,

        [Parameter(Mandatory)]
        [string]$TargetColumn,

        [Parameter(Mandatory)]
        [string]$MappingFile
    )

    if (-not (Test-Path $MappingFile)) {
        throw "Account mapping file not found: $MappingFile"
    }

    # Load the mapping - expects CSV with SourceCode and TargetCode columns (at minimum)
    $mappings = Import-Csv $MappingFile
    $lookupTable = @{}

    foreach ($m in $mappings) {
        $lookupTable[$m.SourceCode] = $m.TargetCode
    }

    $unmapped = @()

    foreach ($row in $Data) {
        $sourceCode = $row.$SourceColumn

        if ($lookupTable.ContainsKey($sourceCode)) {
            # Add or update the target column
            if ($row.PSObject.Properties.Name -contains $TargetColumn) {
                $row.$TargetColumn = $lookupTable[$sourceCode]
            } else {
                $row | Add-Member -NotePropertyName $TargetColumn -NotePropertyValue $lookupTable[$sourceCode]
            }
        } else {
            $unmapped += $sourceCode
            if ($row.PSObject.Properties.Name -contains $TargetColumn) {
                $row.$TargetColumn = "UNMAPPED_$sourceCode"
            } else {
                $row | Add-Member -NotePropertyName $TargetColumn -NotePropertyValue "UNMAPPED_$sourceCode"
            }
        }
    }

    if ($unmapped.Count -gt 0) {
        $uniqueUnmapped = $unmapped | Sort-Object -Unique
        Write-Warning "Unmapped account codes ($($uniqueUnmapped.Count)): $($uniqueUnmapped -join ', ')"
    }

    return $Data
}

function Remove-Duplicates {
    # Removes duplicate rows based on configurable key columns
    # Keeps the first occurrence
    param(
        [Parameter(Mandatory)]
        [object[]]$Data,

        [Parameter(Mandatory)]
        [string[]]$KeyColumns
    )

    $seen = @{}
    $results = $Data | Where-Object {
        $row = $_
        $key = ($KeyColumns | ForEach-Object { "$($row.$_)" }) -join "|"
        if (-not $seen.ContainsKey($key)) {
            $seen[$key] = $true
            $true
        } else {
            $false
        }
    }

    return @($results)
}

function Validate-Data {
    # Validates data against a set of rules. Returns valid rows and a list of errors.
    # Rules format (from config):
    #   @{
    #     RequiredFields = @("TradeDate", "CUSIP", "Quantity")
    #     NumericFields = @("Quantity", "Price", "Amount")
    #     DateFields = @("TradeDate", "SettleDate")
    #     RangeChecks = @{ Quantity = @{ Min = -999999999; Max = 999999999 }; Price = @{ Min = 0; Max = 999999 } }
    #     CustomChecks = @{ DebitCreditBalance = { param($data) ... } }
    #   }
    param(
        [Parameter(Mandatory)]
        [object[]]$Data,

        [Parameter(Mandatory)]
        [hashtable]$Rules
    )

    $errors = @()
    $validRows = @()

    for ($i = 0; $i -lt $Data.Count; $i++) {
        $row = $Data[$i]
        $rowNum = $i + 1
        $rowValid = $true

        # Required fields
        if ($Rules.RequiredFields) {
            foreach ($field in $Rules.RequiredFields) {
                $val = $row.$field
                if ($null -eq $val -or ($val -is [string] -and [string]::IsNullOrWhiteSpace($val))) {
                    $errors += "Row $($rowNum): Required field '$field' is empty"
                    $rowValid = $false
                }
            }
        }

        # Numeric field checks
        if ($Rules.NumericFields) {
            foreach ($field in $Rules.NumericFields) {
                $val = $row.$field
                if ($null -ne $val -and $val -ne "" -and -not ($val -is [decimal] -or $val -is [double] -or $val -is [int])) {
                    # Try to parse it
                    $parsed = 0
                    if (-not [decimal]::TryParse($val.ToString(), [ref]$parsed)) {
                        $errors += "Row $($rowNum): Field '$field' value '$val' is not numeric"
                        $rowValid = $false
                    }
                }
            }
        }

        # Date field checks
        if ($Rules.DateFields) {
            foreach ($field in $Rules.DateFields) {
                $val = $row.$field
                if ($null -ne $val -and $val -ne "") {
                    if (-not ($val -is [datetime])) {
                        $parsed = [datetime]::MinValue
                        if (-not [datetime]::TryParse($val.ToString(), [ref]$parsed)) {
                            $errors += "Row $($rowNum): Field '$field' value '$val' is not a valid date"
                            $rowValid = $false
                        }
                    }
                }
            }
        }

        # Range checks
        if ($Rules.RangeChecks) {
            foreach ($field in $Rules.RangeChecks.Keys) {
                $val = $row.$field
                if ($null -ne $val -and $val -ne "") {
                    $numVal = 0
                    if ([decimal]::TryParse($val.ToString(), [ref]$numVal)) {
                        $range = $Rules.RangeChecks[$field]
                        if ($range.Min -and $numVal -lt $range.Min) {
                            $errors += "Row $($rowNum): Field '$field' value $numVal is below minimum $($range.Min)"
                            $rowValid = $false
                        }
                        if ($range.Max -and $numVal -gt $range.Max) {
                            $errors += "Row $($rowNum): Field '$field' value $numVal exceeds maximum $($range.Max)"
                            $rowValid = $false
                        }
                    }
                }
            }
        }

        if ($rowValid) {
            $validRows += $row
        }
    }

    # Custom checks (these run against the full dataset)
    if ($Rules.CustomChecks) {
        foreach ($checkName in $Rules.CustomChecks.Keys) {
            $checkResult = & $Rules.CustomChecks[$checkName] $Data
            if ($checkResult) {
                $errors += $checkResult
            }
        }
    }

    return @{
        ValidRows = $validRows
        Errors    = $errors
    }
}
