function Read-SFTPSource {
    <#
    .SYNOPSIS
        Downloads files from an SFTP server matching a pattern.

    .DESCRIPTION
        Connects to SFTP using Posh-SSH module or WinSCP .NET assembly. Downloads files matching
        a glob pattern, optionally archives them on the remote server after download.
        Handles file locking with retry logic.

    .PARAMETER HostName
        SFTP server hostname or IP.

    .PARAMETER RemotePath
        Remote directory path to look for files.

    .PARAMETER LocalPath
        Local directory to download files to.

    .PARAMETER FilePattern
        Glob pattern for matching files (e.g., "trades_*.csv").

    .PARAMETER Port
        SFTP port. Default is 22.

    .PARAMETER CredentialName
        Name of stored credential for authentication.

    .PARAMETER KeyFile
        Path to SSH private key file for key-based auth.

    .PARAMETER ArchiveAfterDownload
        If set, moves downloaded files to an "archive" subfolder on the remote server.

    .PARAMETER MaxRetries
        Number of retry attempts for locked files. Default is 3.

    .PARAMETER RetryDelaySeconds
        Seconds between retries. Default is 30.

    .EXAMPLE
        $files = Read-SFTPSource -HostName "sftp.broker.com" -RemotePath "/outgoing/trades" -LocalPath "C:\feeds\incoming" -FilePattern "trades_20240131*.csv"
    #>

    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$HostName,

        [Parameter(Mandatory = $true)]
        [string]$RemotePath,

        [Parameter(Mandatory = $true)]
        [string]$LocalPath,

        [string]$FilePattern = "*",

        [int]$Port = 22,

        [string]$CredentialName,

        [string]$KeyFile,

        [switch]$ArchiveAfterDownload,

        [int]$MaxRetries = 3,

        [int]$RetryDelaySeconds = 30
    )

    if (-not (Test-Path $LocalPath)) {
        New-Item -Path $LocalPath -ItemType Directory -Force | Out-Null
    }

    # Figure out which SFTP library to use
    $hasPoshSSH = Get-Module -ListAvailable -Name Posh-SSH
    $hasWinSCP = Test-Path "C:\Program Files (x86)\WinSCP\WinSCPnet.dll"

    if ($hasPoshSSH) {
        return Get-FilesViaPoshSSH -HostName $HostName -Port $Port -RemotePath $RemotePath `
            -LocalPath $LocalPath -FilePattern $FilePattern -CredentialName $CredentialName `
            -KeyFile $KeyFile -ArchiveAfterDownload:$ArchiveAfterDownload `
            -MaxRetries $MaxRetries -RetryDelaySeconds $RetryDelaySeconds
    } elseif ($hasWinSCP) {
        return Get-FilesViaWinSCP -HostName $HostName -Port $Port -RemotePath $RemotePath `
            -LocalPath $LocalPath -FilePattern $FilePattern -CredentialName $CredentialName `
            -KeyFile $KeyFile -ArchiveAfterDownload:$ArchiveAfterDownload `
            -MaxRetries $MaxRetries -RetryDelaySeconds $RetryDelaySeconds
    } else {
        throw "No SFTP library found. Install Posh-SSH (Install-Module Posh-SSH) or WinSCP."
    }
}

function Get-FilesViaPoshSSH {
    param($HostName, $Port, $RemotePath, $LocalPath, $FilePattern, $CredentialName, $KeyFile, [switch]$ArchiveAfterDownload, $MaxRetries, $RetryDelaySeconds)

    Import-Module Posh-SSH

    # Get credential
    $cred = $null
    if ($CredentialName) {
        $stored = Resolve-StoredCredential -CredentialName $CredentialName
        $secPwd = ConvertTo-SecureString $stored.Password -AsPlainText -Force
        $cred = New-Object System.Management.Automation.PSCredential($stored.UserName, $secPwd)
    } else {
        $cred = Get-Credential -Message "Enter SFTP credentials for $HostName"
    }

    # Connect
    $sessionParams = @{
        ComputerName = $HostName
        Port         = $Port
        Credential   = $cred
        AcceptKey    = $true
    }
    if ($KeyFile) { $sessionParams.KeyFile = $KeyFile }

    $session = New-SFTPSession @sessionParams
    if (-not $session) { throw "Failed to connect to $HostName" }

    $downloadedFiles = @()

    try {
        # List remote files
        $remoteFiles = Get-SFTPChildItem -SessionId $session.SessionId -Path $RemotePath |
            Where-Object { -not $_.IsDirectory -and $_.Name -like $FilePattern }

        if ($remoteFiles.Count -eq 0) {
            Write-Warning "No files matching '$FilePattern' found in $RemotePath on $HostName"
            return @()
        }

        foreach ($file in $remoteFiles) {
            $remotePath_full = "$RemotePath/$($file.Name)"
            $localFile = Join-Path $LocalPath $file.Name

            $downloaded = $false
            for ($attempt = 1; $attempt -le $MaxRetries; $attempt++) {
                try {
                    Get-SFTPItem -SessionId $session.SessionId -Path $remotePath_full -Destination $LocalPath -Force
                    $downloaded = $true
                    break
                } catch {
                    if ($attempt -lt $MaxRetries) {
                        Write-Warning "Download attempt $attempt failed for $($file.Name), retrying in ${RetryDelaySeconds}s: $_"
                        Start-Sleep -Seconds $RetryDelaySeconds
                    } else {
                        throw "Failed to download $($file.Name) after $MaxRetries attempts: $_"
                    }
                }
            }

            if ($downloaded) {
                $downloadedFiles += $localFile

                if ($ArchiveAfterDownload) {
                    $archivePath = "$RemotePath/archive"
                    # Create archive dir if it doesn't exist
                    try { New-SFTPItem -SessionId $session.SessionId -Path $archivePath -ItemType Directory -ErrorAction SilentlyContinue } catch {}

                    $timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
                    $archiveFile = "$archivePath/$timestamp`_$($file.Name)"
                    Rename-SFTPFile -SessionId $session.SessionId -Path $remotePath_full -NewName $archiveFile
                }
            }
        }
    } finally {
        Remove-SFTPSession -SessionId $session.SessionId -ErrorAction SilentlyContinue | Out-Null
    }

    return $downloadedFiles
}

function Get-FilesViaWinSCP {
    param($HostName, $Port, $RemotePath, $LocalPath, $FilePattern, $CredentialName, $KeyFile, [switch]$ArchiveAfterDownload, $MaxRetries, $RetryDelaySeconds)

    Add-Type -Path "C:\Program Files (x86)\WinSCP\WinSCPnet.dll"

    $stored = if ($CredentialName) { Resolve-StoredCredential -CredentialName $CredentialName } else { $null }

    $sessionOptions = New-Object WinSCP.SessionOptions -Property @{
        Protocol              = [WinSCP.Protocol]::Sftp
        HostName              = $HostName
        PortNumber            = $Port
        GiveUpSecurityAndAcceptAnySshHostKey = $true  # not ideal but common in enterprise
    }

    if ($stored) {
        $sessionOptions.UserName = $stored.UserName
        $sessionOptions.Password = $stored.Password
    }
    if ($KeyFile) { $sessionOptions.SshPrivateKeyPath = $KeyFile }

    $session = New-Object WinSCP.Session
    $downloadedFiles = @()

    try {
        $session.Open($sessionOptions)

        $remoteDir = $session.ListDirectory($RemotePath)
        $matchingFiles = $remoteDir.Files | Where-Object { -not $_.IsDirectory -and $_.Name -like $FilePattern }

        foreach ($file in $matchingFiles) {
            $remotePath_full = "$RemotePath/$($file.Name)"
            $localFile = Join-Path $LocalPath $file.Name

            $downloaded = $false
            for ($attempt = 1; $attempt -le $MaxRetries; $attempt++) {
                try {
                    $transferResult = $session.GetFiles($remotePath_full, $localFile)
                    $transferResult.Check()
                    $downloaded = $true
                    break
                } catch {
                    if ($attempt -lt $MaxRetries) {
                        Write-Warning "Download attempt $attempt failed for $($file.Name), retrying..."
                        Start-Sleep -Seconds $RetryDelaySeconds
                    } else {
                        throw "Failed to download $($file.Name) after $MaxRetries attempts: $_"
                    }
                }
            }

            if ($downloaded) {
                $downloadedFiles += $localFile

                if ($ArchiveAfterDownload) {
                    $archivePath = "$RemotePath/archive"
                    try { $session.CreateDirectory($archivePath) } catch {}

                    $timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
                    $archiveFile = "$archivePath/${timestamp}_$($file.Name)"
                    $session.MoveFile($remotePath_full, $archiveFile)
                }
            }
        }
    } finally {
        $session.Dispose()
    }

    return $downloadedFiles
}
