@{
    # Pipeline identification
    PipelineName = "DailyTradeImport"
    Description  = "Pulls daily trade file from broker SFTP, maps to internal schema, loads to SQL staging"
    Schedule     = "Daily 6:00 AM"  # documentation only - actual schedule is in Task Scheduler

    # ==========================================
    # SOURCE CONFIGURATION
    # ==========================================
    Source = @{
        # Source type: CSV, Excel, SQL, SFTP
        Type = "CSV"

        # Path supports {RunDate} placeholder, replaced at runtime
        Path = "C:\feeds\incoming\trades_{RunDate}.csv"

        # Date format for the {RunDate} substitution
        DateFormat = "yyyyMMdd"

        # CSV-specific settings
        Delimiter = ","
        HeaderRow = 1
        Encoding  = "UTF8"

        # Columns that MUST exist in the source file or the pipeline fails
        ExpectedColumns = @(
            "TRADE_DATE"
            "SETTLE_DATE"
            "CUSIP"
            "TICKER"
            "BUY_SELL"
            "QUANTITY"
            "PRICE"
            "GROSS_AMOUNT"
            "NET_AMOUNT"
            "BROKER_CODE"
            "ACCOUNT_ID"
        )
    }

    # For SFTP source, you'd use something like:
    # Source = @{
    #     Type = "SFTP"
    #     Host = "sftp.broker.com"
    #     RemotePath = "/outgoing/trades"
    #     LocalPath = "C:\feeds\incoming"
    #     FilePattern = "trades_{RunDate}*.csv"
    #     Port = 22
    #     CredentialName = "BrokerSFTP"
    #     ArchiveAfterDownload = $true
    #     Delimiter = ","
    # }

    # For SQL source:
    # Source = @{
    #     Type = "SQL"
    #     Server = "SQLPROD01"
    #     Database = "TradingDB"
    #     Query = "SELECT * FROM vw_DailyTrades WHERE TradeDate = '{RunDate}'"
    #     UseWindowsAuth = $true
    #     Timeout = 120
    # }

    # ==========================================
    # TRANSFORM CONFIGURATION
    # ==========================================
    Transform = @{
        # Column mapping: TargetColumn = "SourceColumn"
        # Maps the broker's column names to our internal standard
        ColumnMapping = @{
            TradeDate   = "TRADE_DATE"
            SettleDate  = "SETTLE_DATE"
            CUSIP       = "CUSIP"
            Ticker      = "TICKER"
            Side        = "BUY_SELL"
            Quantity    = "QUANTITY"
            Price       = "PRICE"
            GrossAmount = "GROSS_AMOUNT"
            NetAmount   = "NET_AMOUNT"
            BrokerCode  = "BROKER_CODE"
            AccountId   = "ACCOUNT_ID"
        }

        # Columns containing dates - will be normalized to yyyy-MM-dd
        DateColumns = @("TradeDate", "SettleDate")

        # Optional: hint for date parsing if the source uses a non-standard format
        # DateInputFormat = "dd-MMM-yy"

        # Columns containing monetary amounts - will be cleaned up
        AmountColumns = @("Quantity", "Price", "GrossAmount", "NetAmount")

        # Account code mapping
        AccountCodeMapping = @{
            SourceColumn = "BrokerCode"
            TargetColumn = "InternalBrokerCode"
            MappingFile  = "C:\ETL\config\broker_code_mapping.csv"
        }

        # Deduplication - remove rows with duplicate keys
        DeduplicateKeys = @("TradeDate", "CUSIP", "AccountId", "Side", "Quantity")

        # Continue loading even if some rows fail validation (bad rows are dropped)
        ContinueOnValidationError = $true

        # Validation rules
        Validation = @{
            RequiredFields = @("TradeDate", "CUSIP", "Quantity", "Price")
            NumericFields  = @("Quantity", "Price", "GrossAmount", "NetAmount")
            DateFields     = @("TradeDate", "SettleDate")
            RangeChecks    = @{
                Price = @{ Min = 0; Max = 999999 }
            }
        }
    }

    # ==========================================
    # DESTINATION CONFIGURATION
    # ==========================================
    Destination = @{
        # Destination type: Excel, SQL, CSV
        Type = "SQL"

        Server   = "SQLPROD01"
        Database = "TradingDB"
        Table    = "staging.DailyTrades"
        Mode     = "TruncateAndLoad"  # or "Insert" for incremental

        UseWindowsAuth = $true
        BatchSize      = 5000
    }

    # For Excel destination:
    # Destination = @{
    #     Type = "Excel"
    #     Path = "C:\output\trades_{RunDate}.xlsx"
    #     DateFormat = "yyyyMMdd"
    #     SheetName = "Trades"
    #     TableName = "tblDailyTrades"
    #     Mode = "Overwrite"
    # }

    # For CSV destination:
    # Destination = @{
    #     Type = "CSV"
    #     Path = "C:\output\trades_{RunDate}.csv"
    #     DateFormat = "yyyyMMdd"
    # }

    # ==========================================
    # NOTIFICATIONS
    # ==========================================
    Notifications = @{
        OnFailure = @{
            To         = @("etl-alerts@company.com")
            From       = "etl-pipeline@company.com"
            SmtpServer = "smtp.company.com"
        }
        # Uncomment to get success notifications too:
        # OnSuccess = @{
        #     To         = @("etl-alerts@company.com")
        #     From       = "etl-pipeline@company.com"
        #     SmtpServer = "smtp.company.com"
        # }
    }
}
