# PowerShell ETL Pipeline

Automated ETL pipeline for finance and accounting data feeds. Pulls data from multiple sources, standardizes it, and loads it where it needs to go. Built to handle the monthly grind of trade files, position feeds, GL imports, and market data pulls without babysitting.

## What It Does

**Extract** from:
- CSV and delimited files (handles encoding quirks, BOM characters, headers on weird rows)
- Excel workbooks (multiple sheets, named ranges, data not starting on row 1)
- SQL Server (parameterized queries, Windows or SQL auth)
- SFTP drops (pattern matching, auto-archive after download)
- REST APIs (paginated pulls, token auth)

**Transform**:
- Column mapping to standardized schemas
- Date normalization (ISO 8601) - handles Excel serial dates, MM/DD/YYYY, DD-Mon-YY, etc.
- Amount parsing - parenthetical negatives, currency symbols, European decimals
- Account code mapping to internal chart of accounts
- Deduplication by configurable key columns
- Validation - required fields, type checks, range checks

**Load** to:
- Formatted Excel workbooks (auto-tables, headers, append or overwrite)
- SQL Server tables (bulk insert, truncate-and-load or incremental)
- CSV exports

## Setup

1. Clone the repo
2. Install the ImportExcel module if you want Excel output:
   ```powershell
   Install-Module ImportExcel -Scope CurrentUser
   ```
3. For SFTP, install one of:
   ```powershell
   Install-Module Posh-SSH -Scope CurrentUser
   # or install WinSCP and its .NET assembly
   ```
4. Copy `config/sample-pipeline.psd1` to create your pipeline config
5. Run it:
   ```powershell
   .\src\Start-Pipeline.ps1 -ConfigPath .\config\my-pipeline.psd1
   ```

## Usage

### Run a specific pipeline
```powershell
.\src\Start-Pipeline.ps1 -ConfigPath .\config\trade-feed.psd1 -PipelineName "DailyTrades"
```

### Run for a specific date
```powershell
.\src\Start-Pipeline.ps1 -ConfigPath .\config\positions.psd1 -RunDate "2024-01-31"
```

### Dry run (no loading, just extract and transform)
```powershell
.\src\Start-Pipeline.ps1 -ConfigPath .\config\gl-import.psd1 -DryRun
```

## Common Use Cases

- **Trade file processing** - Pick up trade CSVs from SFTP, validate, map broker codes, load to SQL
- **Position feeds** - Pull positions from custodian API, reconcile against internal, export exceptions to Excel
- **GL imports** - Read journal entry files, map accounts, validate debits = credits, load to GL staging table
- **Market data pulls** - Hit pricing API, merge with positions, calculate NAV, output to Excel workbook
- **Month-end reconciliation** - Pull from multiple sources, match on keys, flag breaks, email summary

## Scheduling

Use Windows Task Scheduler. Example for a daily 6 AM run:

```powershell
$Action = New-ScheduledTaskAction -Execute "powershell.exe" `
    -Argument "-NoProfile -ExecutionPolicy Bypass -File C:\ETL\src\Start-Pipeline.ps1 -ConfigPath C:\ETL\config\daily-trades.psd1"
$Trigger = New-ScheduledTaskTrigger -Daily -At 6am
Register-ScheduledTask -TaskName "ETL-DailyTrades" -Action $Action -Trigger $Trigger -RunLevel Highest
```

## Logging

Logs go to `logs/` with daily rotation. Each run creates a structured log with timing and row counts per step. Errors trigger email alerts if configured in the pipeline config.

Check past runs:
```powershell
. .\src\Logging\Write-PipelineLog.ps1
Get-PipelineHistory -LogPath .\logs -Last 10
```

## Project Structure

```
src/
  Start-Pipeline.ps1          # Main orchestrator
  Extract/
    Read-CSVSource.ps1         # CSV/delimited file reader
    Read-ExcelSource.ps1       # Excel workbook reader
    Read-SQLSource.ps1         # SQL Server query runner
    Read-SFTPSource.ps1        # SFTP file downloader
  Transform/
    ConvertTo-StandardFormat.ps1  # All transform functions
  Load/
    Write-ExcelOutput.ps1      # Excel workbook writer
    Write-SQLDestination.ps1   # SQL Server bulk loader
  Logging/
    Write-PipelineLog.ps1      # Logging and alerting
config/
  sample-pipeline.psd1        # Example pipeline config
logs/                          # Created at runtime
```
