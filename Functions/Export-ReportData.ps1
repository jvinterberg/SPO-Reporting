function Export-ReportDataset {
    <#
    .SYNOPSIS
        Exports a dataset array to CSV and/or JSON with consistent error handling.
    .PARAMETER Data
        The array of objects to export.
    .PARAMETER FilePath
        Destination file path (should end in .csv — JSON path is derived automatically).
    .PARAMETER Format
        'CSV', 'JSON', or 'Both'. Default: CSV.
    .PARAMETER DatasetName
        Human-readable name used in log messages.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [object[]]$Data,

        [Parameter(Mandatory)]
        [string]$FilePath,

        [ValidateSet('CSV', 'JSON', 'Both')]
        [string]$Format = 'CSV',

        [string]$DatasetName = 'Dataset'
    )

    if (-not $Data -or $Data.Count -eq 0) {
        Write-Log "No data to export for '$DatasetName' — skipping" 'WARN'
        return
    }

    $exported = @()

    try {
        if ($Format -in 'CSV', 'Both') {
            $Data | Export-Csv -Path $FilePath -NoTypeInformation -Encoding UTF8 -Force
            Write-Log "CSV exported: $FilePath  ($($Data.Count) rows)" 'SUCCESS'
            $exported += $FilePath
        }

        if ($Format -in 'JSON', 'Both') {
            $jsonPath = [System.IO.Path]::ChangeExtension($FilePath, '.json')
            $Data | ConvertTo-Json -Depth 6 | Set-Content -Path $jsonPath -Encoding UTF8 -Force
            Write-Log "JSON exported: $jsonPath" 'SUCCESS'
            $exported += $jsonPath
        }
    }
    catch {
        Write-Log "Failed to export '$DatasetName' — $($_.Exception.Message)" 'ERROR'
    }

    return $exported
}


function Append-ReportRow {
    <#
    .SYNOPSIS
        Thread-safe streaming append of a single object row to a CSV file.
        Writes the header row automatically if the file does not yet exist.
    .PARAMETER Row
        The PSCustomObject to append.
    .PARAMETER FilePath
        Destination CSV file path.
    .PARAMETER Mutex
        Optional System.Threading.Mutex for thread-safe writes in parallel blocks.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [PSCustomObject]$Row,

        [Parameter(Mandatory)]
        [string]$FilePath,

        [System.Threading.Mutex]$Mutex
    )

    try {
        if ($Mutex) { [void]$Mutex.WaitOne(30000) }

        $fileExists = (Test-Path $FilePath) -and (Get-Item $FilePath).Length -gt 0

        if (-not $fileExists) {
            $Row | Export-Csv -Path $FilePath -NoTypeInformation -Encoding UTF8 -Force
        }
        else {
            $Row | ConvertTo-Csv -NoTypeInformation |
                Select-Object -Skip 1 |
                Add-Content -Path $FilePath -Encoding UTF8
        }
    }
    finally {
        if ($Mutex) { $Mutex.ReleaseMutex() }
    }
}


function Write-ConsoleSummary {
    <#
    .SYNOPSIS
        Prints a coloured summary box to the console at the end of the run.
    .PARAMETER RunSummary
        Hashtable containing run statistics.
    .PARAMETER ExportedFiles
        List of exported file paths.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [hashtable]$RunSummary,

        [string[]]$ExportedFiles = @()
    )

    $line   = '=' * 70
    $header = '  SHAREPOINT ONLINE GOVERNANCE REPORT — RUN SUMMARY'

    Write-Host ''
    Write-Host $line           -ForegroundColor Magenta
    Write-Host $header         -ForegroundColor Magenta
    Write-Host $line           -ForegroundColor Magenta
    Write-Host "  Tenant           : $($RunSummary.TenantName)"     -ForegroundColor White
    Write-Host "  Report Date      : $($RunSummary.ReportDate)"     -ForegroundColor White
    Write-Host "  Duration         : $($RunSummary.Duration)"       -ForegroundColor White
    Write-Host ''
    Write-Host "  Sites scanned    : $($RunSummary.SitesScanned)"   -ForegroundColor Cyan
    Write-Host "  Libraries found  : $($RunSummary.LibrariesFound)" -ForegroundColor Cyan
    Write-Host "  Large files found: $($RunSummary.LargeFilesFound)"-ForegroundColor Cyan
    Write-Host ''

    if ($RunSummary.ErrorCount -gt 0) {
        Write-Host "  Errors           : $($RunSummary.ErrorCount)" -ForegroundColor Red
    }
    else {
        Write-Host "  Errors           : 0" -ForegroundColor Green
    }

    if ($RunSummary.WarningCount -gt 0) {
        Write-Host "  Warnings         : $($RunSummary.WarningCount)" -ForegroundColor Yellow
    }

    Write-Host ''
    Write-Host '  Exported files:' -ForegroundColor White
    foreach ($f in $ExportedFiles) {
        Write-Host "    $f" -ForegroundColor Gray
    }
    Write-Host $line -ForegroundColor Magenta
    Write-Host ''
}
