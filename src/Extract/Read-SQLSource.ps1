function Read-SQLSource {
    <#
    .SYNOPSIS
        Executes a SQL query and returns results as PowerShell objects.

    .DESCRIPTION
        Connects to SQL Server using either Windows authentication or SQL auth from the Windows
        Credential Manager. Supports parameterized queries and configurable timeout.

    .PARAMETER Server
        SQL Server instance name (e.g., "SERVER01" or "SERVER01\INSTANCE").

    .PARAMETER Database
        Database name.

    .PARAMETER Query
        SQL query to execute.

    .PARAMETER UseWindowsAuth
        Use Windows integrated authentication. Default is true.

    .PARAMETER CredentialName
        Name of the credential in Windows Credential Manager for SQL auth.
        Use cmdkey to store: cmdkey /generic:MyDB /user:sa /pass:secret

    .PARAMETER Timeout
        Query timeout in seconds. Default is 120.

    .PARAMETER Parameters
        Hashtable of query parameters. Keys should match parameter names in the query (without @).

    .EXAMPLE
        $data = Read-SQLSource -Server "SQLPROD01" -Database "Trading" -Query "SELECT * FROM Trades WHERE TradeDate = @RunDate" -Parameters @{RunDate = '2024-01-31'}
    #>

    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Server,

        [Parameter(Mandatory = $true)]
        [string]$Database,

        [Parameter(Mandatory = $true)]
        [string]$Query,

        [switch]$UseWindowsAuth = $true,

        [string]$CredentialName,

        [int]$Timeout = 120,

        [hashtable]$Parameters
    )

    # Build connection string
    if ($UseWindowsAuth -and -not $CredentialName) {
        $connString = "Server=$Server;Database=$Database;Integrated Security=True;Connect Timeout=30;"
    } elseif ($CredentialName) {
        # Pull from Windows Credential Manager
        $cred = Resolve-StoredCredential -CredentialName $CredentialName
        $connString = "Server=$Server;Database=$Database;User Id=$($cred.UserName);Password=$($cred.Password);Connect Timeout=30;"
    } else {
        throw "Must specify either -UseWindowsAuth or -CredentialName"
    }

    $connection = $null
    $command = $null

    try {
        $connection = New-Object System.Data.SqlClient.SqlConnection($connString)
        $connection.Open()

        $command = $connection.CreateCommand()
        $command.CommandText = $Query
        $command.CommandTimeout = $Timeout

        # Add parameters if provided
        if ($Parameters) {
            foreach ($key in $Parameters.Keys) {
                $paramName = if ($key.StartsWith("@")) { $key } else { "@$key" }
                $command.Parameters.AddWithValue($paramName, $Parameters[$key]) | Out-Null
            }
        }

        $adapter = New-Object System.Data.SqlClient.SqlDataAdapter($command)
        $dataSet = New-Object System.Data.DataSet

        $rowCount = $adapter.Fill($dataSet)

        if ($dataSet.Tables.Count -eq 0) { return @() }

        # Convert DataTable to PSCustomObject array
        $results = @()
        $table = $dataSet.Tables[0]

        foreach ($row in $table.Rows) {
            $obj = [ordered]@{}
            foreach ($col in $table.Columns) {
                $val = $row[$col.ColumnName]
                if ($val -is [DBNull]) { $val = $null }
                $obj[$col.ColumnName] = $val
            }
            $results += [PSCustomObject]$obj
        }

        return $results

    } catch [System.Data.SqlClient.SqlException] {
        $sqlEx = $_.Exception
        throw "SQL Error (Severity $($sqlEx.Class)): $($sqlEx.Message) [Server: $Server, Database: $Database]"
    } finally {
        if ($command) { $command.Dispose() }
        if ($connection -and $connection.State -eq 'Open') { $connection.Close() }
        if ($connection) { $connection.Dispose() }
    }
}

function Resolve-StoredCredential {
    # Reads credentials from Windows Credential Manager
    # Requires the CredentialManager module or falls back to cmdkey parsing
    param([string]$CredentialName)

    # Try the CredentialManager module first
    $credModule = Get-Module -ListAvailable -Name CredentialManager
    if ($credModule) {
        Import-Module CredentialManager
        $cred = CredentialManager\Get-StoredCredential -Target $CredentialName
        if ($cred) {
            return @{
                UserName = $cred.UserName
                Password = $cred.GetNetworkCredential().Password
            }
        }
    }

    # Fallback: try to use cmdkey output (hacky but works)
    $cmdkeyOutput = cmdkey /list:$CredentialName 2>&1
    if ($cmdkeyOutput -match "User:\s+(.+)") {
        $user = $Matches[1].Trim()
        # Can't actually get password from cmdkey /list, so prompt
        Write-Warning "Cannot retrieve password from Credential Manager without CredentialManager module."
        Write-Warning "Install it: Install-Module CredentialManager -Scope CurrentUser"
        $secPwd = Read-Host "Enter password for $user on $CredentialName" -AsSecureString
        $bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($secPwd)
        $pwd = [Runtime.InteropServices.Marshal]::PtrToStringAuto($bstr)
        [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)

        return @{ UserName = $user; Password = $pwd }
    }

    throw "Credential '$CredentialName' not found. Store it with: cmdkey /generic:$CredentialName /user:USERNAME /pass:PASSWORD"
}
