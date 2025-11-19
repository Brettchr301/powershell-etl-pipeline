<#
.SYNOPSIS
    Main ETL pipeline orchestrator. Reads a pipeline config and runs extract, transform, load steps in sequence.

.DESCRIPTION
    Runs a configured ETL pipeline end-to-end. Each step is timed and row counts are tracked.
    On failure, sends an alert email if notifications are configured. Supports dry-run mode
    which skips the load step.

.PARAMETER ConfigPath
    Path to the pipeline .psd1 config file.

.PARAMETER PipelineName
    Optional name filter. If the config has multiple pipelines, runs only the named one.

.PARAMETER RunDate
    Date to use for the pipeline run. Defaults to today. Format: yyyy-MM-dd

.PARAMETER DryRun
    If set, runs extract and transform but skips loading. Good for testing.

.EXAMPLE
    .\Start-Pipeline.ps1 -ConfigPath ..\config\trade-feed.psd1
    .\Start-Pipeline.ps1 -ConfigPath ..\config\positions.psd1 -RunDate "2024-01-31" -DryRun
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$ConfigPath,

    [string]$PipelineName,

    [string]$RunDate,

    [switch]$DryRun
)

$ErrorActionPreference = "Stop"

# Figure out paths relative to this script
$ScriptRoot = $PSScriptRoot
$ProjectRoot = Split-Path $ScriptRoot -Parent

# Dot-source all the modules we need
. "$ScriptRoot\Logging\Write-PipelineLog.ps1"
. "$ScriptRoot\Extract\Read-CSVSource.ps1"
. "$ScriptRoot\Extract\Read-ExcelSource.ps1"
. "$ScriptRoot\Extract\Read-SQLSource.ps1"
. "$ScriptRoot\Extract\Read-SFTPSource.ps1"
. "$ScriptRoot\Transform\ConvertTo-StandardFormat.ps1"
. "$ScriptRoot\Load\Write-ExcelOutput.ps1"
. "$ScriptRoot\Load\Write-SQLDestination.ps1"

# Set up the run date
if ($RunDate) {
    $effectiveDate = [datetime]::ParseExact($RunDate, "yyyy-MM-dd", $null)
} else {
    $effectiveDate = (Get-Date).Date
}

$runId = "{0:yyyyMMdd_HHmmss}" -f (Get-Date)

# Make sure logs directory exists
$logDir = Join-Path $ProjectRoot "logs"
if (-not (Test-Path $logDir)) { New-Item -Path $logDir -ItemType Directory -Force | Out-Null }

# Load config
if (-not (Test-Path $ConfigPath)) {
    Write-Error "Config not found: $ConfigPath"
    exit 1
}

$config = Import-PowerShellDataFile $ConfigPath
Write-PipelineLog -Message "Loaded config from $ConfigPath" -Level INFO -LogPath $logDir -RunId $runId

# If there's a pipeline name filter, check it matches
if ($PipelineName -and $config.PipelineName -ne $PipelineName) {
    Write-PipelineLog -Message "Pipeline name '$($config.PipelineName)' doesn't match filter '$PipelineName', skipping." -Level INFO -LogPath $logDir -RunId $runId
    exit 0
}

$pipelineName = $config.PipelineName
Write-PipelineLog -Message "=== Starting pipeline: $pipelineName (RunDate: $($effectiveDate.ToString('yyyy-MM-dd')), RunId: $runId) ===" -Level INFO -LogPath $logDir -RunId $runId

if ($DryRun) {
    Write-PipelineLog -Message "*** DRY RUN MODE - Load step will be skipped ***" -Level WARN -LogPath $logDir -RunId $runId
}

$pipelineTimer = [System.Diagnostics.Stopwatch]::StartNew()
$stepResults = @()
$allData = $null

try {
    # ============================================
    # EXTRACT
    # ============================================
    $stepTimer = [System.Diagnostics.Stopwatch]::StartNew()
    Write-PipelineLog -Message "--- Extract phase starting ---" -Level INFO -LogPath $logDir -RunId $runId

    $sourceConfig = $config.Source
    $extractedData = $null

    switch ($sourceConfig.Type) {
        "CSV" {
            $sourcePath = $sourceConfig.Path -replace '\{RunDate\}', $effectiveDate.ToString($(if ($sourceConfig.DateFormat) { $sourceConfig.DateFormat } else { "yyyyMMdd" }))
            Write-PipelineLog -Message "Extracting CSV from: $sourcePath" -Level INFO -LogPath $logDir -RunId $runId

            $csvParams = @{ Path = $sourcePath }
            if ($sourceConfig.Delimiter) { $csvParams.Delimiter = $sourceConfig.Delimiter }
            if ($sourceConfig.HeaderRow) { $csvParams.HeaderRow = $sourceConfig.HeaderRow }
            if ($sourceConfig.Encoding) { $csvParams.Encoding = $sourceConfig.Encoding }
            if ($sourceConfig.ExpectedColumns) { $csvParams.ExpectedColumns = $sourceConfig.ExpectedColumns }

            $extractedData = Read-CSVSource @csvParams
        }
        "Excel" {
            $sourcePath = $sourceConfig.Path -replace '\{RunDate\}', $effectiveDate.ToString($(if ($sourceConfig.DateFormat) { $sourceConfig.DateFormat } else { "yyyyMMdd" }))
            Write-PipelineLog -Message "Extracting Excel from: $sourcePath" -Level INFO -LogPath $logDir -RunId $runId

            $xlParams = @{ Path = $sourcePath }
            if ($sourceConfig.SheetName) { $xlParams.SheetName = $sourceConfig.SheetName }
            if ($sourceConfig.StartRow) { $xlParams.StartRow = $sourceConfig.StartRow }
            if ($sourceConfig.HeaderRow) { $xlParams.HeaderRow = $sourceConfig.HeaderRow }

            $extractedData = Read-ExcelSource @xlParams
        }
        "SQL" {
            Write-PipelineLog -Message "Extracting from SQL: $($sourceConfig.Server)/$($sourceConfig.Database)" -Level INFO -LogPath $logDir -RunId $runId

            $sqlParams = @{
                Server   = $sourceConfig.Server
                Database = $sourceConfig.Database
                Query    = $sourceConfig.Query -replace '\{RunDate\}', $effectiveDate.ToString("yyyy-MM-dd")
            }
            if ($sourceConfig.UseWindowsAuth) { $sqlParams.UseWindowsAuth = $true }
            if ($sourceConfig.CredentialName) { $sqlParams.CredentialName = $sourceConfig.CredentialName }
            if ($sourceConfig.Timeout) { $sqlParams.Timeout = $sourceConfig.Timeout }

            $extractedData = Read-SQLSource @sqlParams
        }
        "SFTP" {
            Write-PipelineLog -Message "Extracting from SFTP: $($sourceConfig.Host):$($sourceConfig.RemotePath)" -Level INFO -LogPath $logDir -RunId $runId

            $sftpParams = @{
                HostName   = $sourceConfig.Host
                RemotePath = $sourceConfig.RemotePath
                LocalPath  = $(if ($sourceConfig.LocalPath) { $sourceConfig.LocalPath } else { Join-Path $ProjectRoot "downloads" })
            }
            if ($sourceConfig.FilePattern) { $sftpParams.FilePattern = $sourceConfig.FilePattern -replace '\{RunDate\}', $effectiveDate.ToString("yyyyMMdd") }
            if ($sourceConfig.Port) { $sftpParams.Port = $sourceConfig.Port }
            if ($sourceConfig.CredentialName) { $sftpParams.CredentialName = $sourceConfig.CredentialName }
            if ($sourceConfig.ArchiveAfterDownload) { $sftpParams.ArchiveAfterDownload = $true }

            $downloadedFiles = Read-SFTPSource @sftpParams
            Write-PipelineLog -Message "Downloaded $($downloadedFiles.Count) file(s) from SFTP" -Level INFO -LogPath $logDir -RunId $runId

            # Now read each downloaded file as CSV (most common case for SFTP drops)
            $extractedData = @()
            foreach ($f in $downloadedFiles) {
                $csvParams = @{ Path = $f }
                if ($sourceConfig.Delimiter) { $csvParams.Delimiter = $sourceConfig.Delimiter }
                $extractedData += Read-CSVSource @csvParams
            }
        }
        default {
            throw "Unknown source type: $($sourceConfig.Type)"
        }
    }

    $extractCount = @($extractedData).Count
    $stepTimer.Stop()

    $stepResults += [PSCustomObject]@{
        Step     = "Extract"
        Rows     = $extractCount
        Duration = $stepTimer.Elapsed.TotalSeconds
        Status   = "OK"
    }
    Write-PipelineLog -Message "Extract complete: $extractCount rows in $([math]::Round($stepTimer.Elapsed.TotalSeconds, 2))s" -Level INFO -LogPath $logDir -RunId $runId

    # ============================================
    # TRANSFORM
    # ============================================
    $stepTimer = [System.Diagnostics.Stopwatch]::StartNew()
    Write-PipelineLog -Message "--- Transform phase starting ---" -Level INFO -LogPath $logDir -RunId $runId

    $transformedData = $extractedData
    $transformConfig = $config.Transform

    # Column mapping
    if ($transformConfig.ColumnMapping) {
        Write-PipelineLog -Message "Applying column mapping" -Level INFO -LogPath $logDir -RunId $runId
        $transformedData = ConvertTo-StandardFormat -Data $transformedData -ColumnMapping $transformConfig.ColumnMapping
    }

    # Date normalization
    if ($transformConfig.DateColumns) {
        Write-PipelineLog -Message "Normalizing date columns: $($transformConfig.DateColumns -join ', ')" -Level INFO -LogPath $logDir -RunId $runId
        $transformedData = Convert-DateFormats -Data $transformedData -DateColumns $transformConfig.DateColumns -InputFormat $transformConfig.DateInputFormat
    }

    # Amount formatting
    if ($transformConfig.AmountColumns) {
        Write-PipelineLog -Message "Normalizing amount columns: $($transformConfig.AmountColumns -join ', ')" -Level INFO -LogPath $logDir -RunId $runId
        $transformedData = Convert-AmountFormats -Data $transformedData -AmountColumns $transformConfig.AmountColumns
    }

    # Account code mapping
    if ($transformConfig.AccountCodeMapping) {
        Write-PipelineLog -Message "Mapping account codes" -Level INFO -LogPath $logDir -RunId $runId
        $transformedData = Map-AccountCodes -Data $transformedData `
            -SourceColumn $transformConfig.AccountCodeMapping.SourceColumn `
            -TargetColumn $transformConfig.AccountCodeMapping.TargetColumn `
            -MappingFile $transformConfig.AccountCodeMapping.MappingFile
    }

    # Dedup
    if ($transformConfig.DeduplicateKeys) {
        $beforeCount = @($transformedData).Count
        $transformedData = Remove-Duplicates -Data $transformedData -KeyColumns $transformConfig.DeduplicateKeys
        $afterCount = @($transformedData).Count
        $dupsRemoved = $beforeCount - $afterCount
        if ($dupsRemoved -gt 0) {
            Write-PipelineLog -Message "Removed $dupsRemoved duplicate rows" -Level WARN -LogPath $logDir -RunId $runId
        }
    }

    # Validation
    if ($transformConfig.Validation) {
        Write-PipelineLog -Message "Running validation checks" -Level INFO -LogPath $logDir -RunId $runId
        $validationResult = Validate-Data -Data $transformedData -Rules $transformConfig.Validation
        if ($validationResult.Errors.Count -gt 0) {
            foreach ($err in $validationResult.Errors) {
                Write-PipelineLog -Message "Validation error: $err" -Level ERROR -LogPath $logDir -RunId $runId
            }
            if (-not $transformConfig.ContinueOnValidationError) {
                throw "Validation failed with $($validationResult.Errors.Count) error(s). Check log for details."
            }
        }
        # Use only the valid rows going forward
        $transformedData = $validationResult.ValidRows
    }

    $transformCount = @($transformedData).Count
    $stepTimer.Stop()

    $stepResults += [PSCustomObject]@{
        Step     = "Transform"
        Rows     = $transformCount
        Duration = $stepTimer.Elapsed.TotalSeconds
        Status   = "OK"
    }
    Write-PipelineLog -Message "Transform complete: $transformCount rows in $([math]::Round($stepTimer.Elapsed.TotalSeconds, 2))s" -Level INFO -LogPath $logDir -RunId $runId

    $allData = $transformedData

    # ============================================
    # LOAD
    # ============================================
    if ($DryRun) {
        Write-PipelineLog -Message "--- Load phase SKIPPED (dry run) ---" -Level WARN -LogPath $logDir -RunId $runId
        $stepResults += [PSCustomObject]@{
            Step     = "Load"
            Rows     = 0
            Duration = 0
            Status   = "SKIPPED"
        }
    } else {
        $stepTimer = [System.Diagnostics.Stopwatch]::StartNew()
        Write-PipelineLog -Message "--- Load phase starting ---" -Level INFO -LogPath $logDir -RunId $runId

        $destConfig = $config.Destination

        switch ($destConfig.Type) {
            "Excel" {
                $destPath = $destConfig.Path -replace '\{RunDate\}', $effectiveDate.ToString($(if ($destConfig.DateFormat) { $destConfig.DateFormat } else { "yyyyMMdd" }))
                Write-PipelineLog -Message "Loading to Excel: $destPath" -Level INFO -LogPath $logDir -RunId $runId

                $xlParams = @{
                    Data = $transformedData
                    Path = $destPath
                }
                if ($destConfig.SheetName) { $xlParams.SheetName = $destConfig.SheetName }
                if ($destConfig.Mode) { $xlParams.Mode = $destConfig.Mode }
                if ($destConfig.TableName) { $xlParams.TableName = $destConfig.TableName }

                Write-ExcelOutput @xlParams
            }
            "SQL" {
                Write-PipelineLog -Message "Loading to SQL: $($destConfig.Server)/$($destConfig.Database).$($destConfig.Table)" -Level INFO -LogPath $logDir -RunId $runId

                $sqlParams = @{
                    Data     = $transformedData
                    Server   = $destConfig.Server
                    Database = $destConfig.Database
                    Table    = $destConfig.Table
                }
                if ($destConfig.Mode) { $sqlParams.Mode = $destConfig.Mode }
                if ($destConfig.UseWindowsAuth) { $sqlParams.UseWindowsAuth = $true }
                if ($destConfig.BatchSize) { $sqlParams.BatchSize = $destConfig.BatchSize }

                Write-SQLDestination @sqlParams
            }
            "CSV" {
                $destPath = $destConfig.Path -replace '\{RunDate\}', $effectiveDate.ToString($(if ($destConfig.DateFormat) { $destConfig.DateFormat } else { "yyyyMMdd" }))
                Write-PipelineLog -Message "Loading to CSV: $destPath" -Level INFO -LogPath $logDir -RunId $runId

                $destDir = Split-Path $destPath -Parent
                if (-not (Test-Path $destDir)) { New-Item -Path $destDir -ItemType Directory -Force | Out-Null }

                $transformedData | Export-Csv -Path $destPath -NoTypeInformation -Encoding UTF8
            }
            default {
                throw "Unknown destination type: $($destConfig.Type)"
            }
        }

        $loadCount = @($transformedData).Count
        $stepTimer.Stop()

        $stepResults += [PSCustomObject]@{
            Step     = "Load"
            Rows     = $loadCount
            Duration = $stepTimer.Elapsed.TotalSeconds
            Status   = "OK"
        }
        Write-PipelineLog -Message "Load complete: $loadCount rows in $([math]::Round($stepTimer.Elapsed.TotalSeconds, 2))s" -Level INFO -LogPath $logDir -RunId $runId
    }

} catch {
    $pipelineTimer.Stop()
    Write-PipelineLog -Message "PIPELINE FAILED: $_" -Level ERROR -LogPath $logDir -RunId $runId
    Write-PipelineLog -Message $_.ScriptStackTrace -Level ERROR -LogPath $logDir -RunId $runId

    # Send alert if configured
    if ($config.Notifications -and $config.Notifications.OnFailure) {
        try {
            Send-AlertEmail -To $config.Notifications.OnFailure.To `
                -From $config.Notifications.OnFailure.From `
                -SmtpServer $config.Notifications.OnFailure.SmtpServer `
                -Subject "ETL FAILED: $pipelineName ($runId)" `
                -Body "Pipeline '$pipelineName' failed at $(Get-Date).`n`nError: $_`n`nStack Trace:`n$($_.ScriptStackTrace)"
        } catch {
            Write-PipelineLog -Message "Failed to send alert email: $_" -Level ERROR -LogPath $logDir -RunId $runId
        }
    }

    exit 1
}

# ============================================
# SUMMARY
# ============================================
$pipelineTimer.Stop()

Write-PipelineLog -Message "=== Pipeline Summary ===" -Level INFO -LogPath $logDir -RunId $runId
$stepResults | ForEach-Object {
    $msg = "  {0}: {1} rows, {2:N2}s [{3}]" -f $_.Step, $_.Rows, $_.Duration, $_.Status
    Write-PipelineLog -Message $msg -Level INFO -LogPath $logDir -RunId $runId
}
Write-PipelineLog -Message "  Total time: $([math]::Round($pipelineTimer.Elapsed.TotalSeconds, 2))s" -Level INFO -LogPath $logDir -RunId $runId
Write-PipelineLog -Message "=== Pipeline complete: $pipelineName ===" -Level INFO -LogPath $logDir -RunId $runId

# Output the summary to the pipeline for callers
$stepResults | Format-Table -AutoSize

# Send success notification if configured
if ($config.Notifications -and $config.Notifications.OnSuccess) {
    try {
        $body = "Pipeline '$pipelineName' completed successfully at $(Get-Date).`n`n"
        $body += ($stepResults | Format-Table -AutoSize | Out-String)
        Send-AlertEmail -To $config.Notifications.OnSuccess.To `
            -From $config.Notifications.OnSuccess.From `
            -SmtpServer $config.Notifications.OnSuccess.SmtpServer `
            -Subject "ETL OK: $pipelineName ($runId)" `
            -Body $body
    } catch {
        Write-PipelineLog -Message "Failed to send success notification: $_" -Level WARN -LogPath $logDir -RunId $runId
    }
}
