function Write-PipelineLog {
    <#
    .SYNOPSIS
        Writes structured log entries to file and console with daily log rotation.

    .DESCRIPTION
        Logs messages with timestamp, level, and run ID to both the console and a daily log file.
        Supports INFO, WARN, and ERROR levels with color-coded console output.

    .PARAMETER Message
        The log message.

    .PARAMETER Level
        Log level: INFO, WARN, or ERROR.

    .PARAMETER LogPath
        Directory for log files.

    .PARAMETER RunId
        Pipeline run identifier for correlating log entries.

    .EXAMPLE
        Write-PipelineLog -Message "Starting extract" -Level INFO -LogPath "C:\ETL\logs" -RunId "20240131_060000"
    #>

    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Message,

        [ValidateSet("INFO", "WARN", "ERROR")]
        [string]$Level = "INFO",

        [string]$LogPath = ".\logs",

        [string]$RunId = "NOID"
    )

    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss.fff"
    $logDate = Get-Date -Format "yyyy-MM-dd"
    $logEntry = "[$timestamp] [$Level] [$RunId] $Message"

    # Console output with color
    switch ($Level) {
        "ERROR" { Write-Host $logEntry -ForegroundColor Red }
        "WARN"  { Write-Host $logEntry -ForegroundColor Yellow }
        default { Write-Host $logEntry -ForegroundColor Gray }
    }

    # File output
    if (-not (Test-Path $LogPath)) {
        New-Item -Path $LogPath -ItemType Directory -Force | Out-Null
    }

    $logFile = Join-Path $LogPath "pipeline_$logDate.log"
    Add-Content -Path $logFile -Value $logEntry -Encoding UTF8

    # If it's an error, also write to a separate error log for easy scanning
    if ($Level -eq "ERROR") {
        $errorLog = Join-Path $LogPath "errors_$logDate.log"
        Add-Content -Path $errorLog -Value $logEntry -Encoding UTF8
    }
}

function Send-AlertEmail {
    # Sends an alert email, typically on pipeline failure
    # Uses Send-MailMessage (or direct SMTP if that's deprecated in your PS version)
    param(
        [Parameter(Mandatory)]
        [string[]]$To,

        [Parameter(Mandatory)]
        [string]$From,

        [Parameter(Mandatory)]
        [string]$SmtpServer,

        [string]$Subject = "ETL Pipeline Alert",

        [string]$Body = "",

        [int]$Port = 25,

        [switch]$UseSsl,

        [string]$CredentialName
    )

    $mailParams = @{
        To         = $To
        From       = $From
        Subject    = $Subject
        Body       = $Body
        SmtpServer = $SmtpServer
        Port       = $Port
    }

    if ($UseSsl) { $mailParams.UseSsl = $true }

    if ($CredentialName) {
        $stored = Resolve-StoredCredential -CredentialName $CredentialName
        $secPwd = ConvertTo-SecureString $stored.Password -AsPlainText -Force
        $cred = New-Object System.Management.Automation.PSCredential($stored.UserName, $secPwd)
        $mailParams.Credential = $cred
    }

    try {
        Send-MailMessage @mailParams
        Write-PipelineLog -Message "Alert email sent to $($To -join ', ')" -Level INFO
    } catch {
        # Don't throw on email failure - it's secondary to the actual pipeline
        Write-Warning "Failed to send alert email: $_"
    }
}

function Get-PipelineHistory {
    # Reads past pipeline run summaries from log files
    # Looks for the "Pipeline Summary" markers in the logs
    param(
        [string]$LogPath = ".\logs",

        [int]$Last = 20,

        [string]$PipelineName
    )

    if (-not (Test-Path $LogPath)) {
        Write-Warning "No log directory found at $LogPath"
        return @()
    }

    $logFiles = Get-ChildItem -Path $LogPath -Filter "pipeline_*.log" | Sort-Object Name -Descending

    $runs = @()

    foreach ($logFile in $logFiles) {
        $content = Get-Content $logFile.FullName -Encoding UTF8

        # Find pipeline start/end markers
        for ($i = 0; $i -lt $content.Count; $i++) {
            $line = $content[$i]

            if ($line -match '\[(\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}\.\d{3})\] \[INFO\] \[(\S+)\] === Starting pipeline: (.+) \(RunDate: (\S+),') {
                $runStart = $Matches[1]
                $runId = $Matches[2]
                $name = $Matches[3]
                $runDate = $Matches[4]

                if ($PipelineName -and $name -ne $PipelineName) { continue }

                # Look for the completion or failure
                $status = "UNKNOWN"
                $totalTime = ""

                for ($j = $i + 1; $j -lt $content.Count; $j++) {
                    if ($content[$j] -match "\[$runId\] === Pipeline complete") {
                        $status = "OK"
                    }
                    if ($content[$j] -match "\[$runId\] PIPELINE FAILED") {
                        $status = "FAILED"
                    }
                    if ($content[$j] -match "\[$runId\]\s+Total time: (\S+)s") {
                        $totalTime = $Matches[1]
                    }
                    # Stop looking once we hit the next pipeline start or end of file
                    if ($j -gt $i + 50) { break }
                }

                $runs += [PSCustomObject]@{
                    RunId        = $runId
                    PipelineName = $name
                    RunDate      = $runDate
                    StartTime    = $runStart
                    Status       = $status
                    Duration     = if ($totalTime) { "${totalTime}s" } else { "N/A" }
                }
            }
        }

        if ($runs.Count -ge $Last) { break }
    }

    return $runs | Select-Object -First $Last
}
