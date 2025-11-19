function Write-SQLDestination {
    <#
    .SYNOPSIS
        Bulk loads data into a SQL Server table.

    .DESCRIPTION
        Inserts data into SQL Server using SqlBulkCopy for performance. Supports truncate-and-load
        (full replace) or incremental insert modes. Validates schema before loading and wraps
        the operation in a transaction.

    .PARAMETER Data
        Array of PSCustomObjects to load.

    .PARAMETER Server
        SQL Server instance name.

    .PARAMETER Database
        Database name.

    .PARAMETER Table
        Target table name (can include schema, e.g., "dbo.Trades").

    .PARAMETER Mode
        "TruncateAndLoad" clears the table first. "Insert" appends. Default is TruncateAndLoad.

    .PARAMETER UseWindowsAuth
        Use Windows integrated authentication.

    .PARAMETER CredentialName
        Credential name for SQL auth.

    .PARAMETER BatchSize
        Number of rows per batch for SqlBulkCopy. Default is 5000.

    .PARAMETER Timeout
        Bulk copy timeout in seconds. Default is 300.

    .EXAMPLE
        Write-SQLDestination -Data $trades -Server "SQLPROD01" -Database "Trading" -Table "staging.DailyTrades" -Mode TruncateAndLoad
    #>

    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [object[]]$Data,

        [Parameter(Mandatory)]
        [string]$Server,

        [Parameter(Mandatory)]
        [string]$Database,

        [Parameter(Mandatory)]
        [string]$Table,

        [ValidateSet("TruncateAndLoad", "Insert")]
        [string]$Mode = "TruncateAndLoad",

        [switch]$UseWindowsAuth = $true,

        [string]$CredentialName,

        [int]$BatchSize = 5000,

        [int]$Timeout = 300
    )

    if ($Data.Count -eq 0) {
        Write-Warning "No data to load into $Table"
        return
    }

    # Build connection string
    if ($UseWindowsAuth -and -not $CredentialName) {
        $connString = "Server=$Server;Database=$Database;Integrated Security=True;Connect Timeout=30;"
    } elseif ($CredentialName) {
        $cred = Resolve-StoredCredential -CredentialName $CredentialName
        $connString = "Server=$Server;Database=$Database;User Id=$($cred.UserName);Password=$($cred.Password);Connect Timeout=30;"
    } else {
        throw "Must specify either -UseWindowsAuth or -CredentialName"
    }

    # Convert PSCustomObjects to a DataTable for SqlBulkCopy
    $dataTable = ConvertTo-DataTable -Data $Data

    $connection = $null
    $transaction = $null

    try {
        $connection = New-Object System.Data.SqlClient.SqlConnection($connString)
        $connection.Open()

        # Validate that the table exists and get its columns
        $schemaCmd = $connection.CreateCommand()
        $schemaCmd.CommandText = "SELECT TOP 0 * FROM $Table"
        try {
            $reader = $schemaCmd.ExecuteReader()
            $tableSchema = $reader.GetSchemaTable()
            $targetColumns = @()
            foreach ($schemaRow in $tableSchema.Rows) {
                $targetColumns += $schemaRow["ColumnName"]
            }
            $reader.Close()
        } catch {
            throw "Table '$Table' does not exist or is not accessible: $_"
        }

        # Check for column mismatches
        $sourceColumns = $dataTable.Columns | ForEach-Object { $_.ColumnName }
        $missingInTarget = $sourceColumns | Where-Object { $_ -notin $targetColumns }
        if ($missingInTarget) {
            Write-Warning "Source columns not in target table (will be skipped): $($missingInTarget -join ', ')"
        }

        # Start transaction
        $transaction = $connection.BeginTransaction()

        # Truncate if needed
        if ($Mode -eq "TruncateAndLoad") {
            $truncCmd = $connection.CreateCommand()
            $truncCmd.Transaction = $transaction
            $truncCmd.CommandText = "TRUNCATE TABLE $Table"
            try {
                $truncCmd.ExecuteNonQuery() | Out-Null
            } catch {
                # TRUNCATE might fail if there are FK constraints, try DELETE instead
                Write-Warning "TRUNCATE failed, trying DELETE: $_"
                $truncCmd.CommandText = "DELETE FROM $Table"
                $truncCmd.ExecuteNonQuery() | Out-Null
            }
        }

        # Bulk copy
        $bulkCopy = New-Object System.Data.SqlClient.SqlBulkCopy($connection, [System.Data.SqlClient.SqlBulkCopyOptions]::Default, $transaction)
        $bulkCopy.DestinationTableName = $Table
        $bulkCopy.BatchSize = $BatchSize
        $bulkCopy.BulkCopyTimeout = $Timeout
        $bulkCopy.NotifyAfter = $BatchSize

        # Map columns - only map columns that exist in both source and target
        foreach ($col in $sourceColumns) {
            if ($col -in $targetColumns) {
                $bulkCopy.ColumnMappings.Add($col, $col) | Out-Null
            }
        }

        # Set up a notification handler for progress
        $rowsCopied = 0
        $bulkCopy.add_SqlRowsCopied({
            param($sender, $e)
            $script:rowsCopied = $e.RowsCopied
            Write-Verbose "Loaded $($e.RowsCopied) rows..."
        })

        $bulkCopy.WriteToServer($dataTable)

        $transaction.Commit()
        Write-Verbose "Successfully loaded $($Data.Count) rows into $Table"

    } catch {
        if ($transaction) {
            try { $transaction.Rollback() } catch {}
        }
        throw "SQL load failed: $_"
    } finally {
        if ($bulkCopy) { $bulkCopy.Close() }
        if ($connection -and $connection.State -eq 'Open') { $connection.Close() }
        if ($connection) { $connection.Dispose() }
    }
}

function ConvertTo-DataTable {
    # Converts an array of PSCustomObjects to a System.Data.DataTable
    # This is needed for SqlBulkCopy
    param(
        [Parameter(Mandatory)]
        [object[]]$Data
    )

    $dt = New-Object System.Data.DataTable

    # Get columns from the first object
    $firstRow = $Data[0]
    $columns = $firstRow.PSObject.Properties

    foreach ($col in $columns) {
        $colType = if ($null -ne $col.Value) { $col.Value.GetType() } else { [string] }

        # Map PS types to SQL-friendly types
        switch ($colType.Name) {
            "DateTime" { $colType = [datetime] }
            "Decimal"  { $colType = [decimal] }
            "Double"   { $colType = [double] }
            "Int32"    { $colType = [int] }
            "Int64"    { $colType = [long] }
            "Boolean"  { $colType = [bool] }
            default    { $colType = [string] }
        }

        $dtCol = New-Object System.Data.DataColumn($col.Name, $colType)
        $dtCol.AllowDBNull = $true
        $dt.Columns.Add($dtCol) | Out-Null
    }

    # Add rows
    foreach ($row in $Data) {
        $dtRow = $dt.NewRow()
        foreach ($col in $columns) {
            $val = $row.($col.Name)
            if ($null -eq $val) {
                $dtRow[$col.Name] = [DBNull]::Value
            } else {
                $dtRow[$col.Name] = $val
            }
        }
        $dt.Rows.Add($dtRow)
    }

    return ,$dt
}
