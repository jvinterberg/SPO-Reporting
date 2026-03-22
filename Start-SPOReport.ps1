#Requires -Version 7.0
#Requires -Modules PnP.PowerShell

<#
.SYNOPSIS
    SharePoint Online Governance & Storage Reporting Tool.

.DESCRIPTION
    Connects to a SharePoint Online tenant using App Registration (PFX certificate)
    or interactive authentication, inventories site collections and document libraries,
    and exports CSV, JSON, and HTML reports suitable for daily governance monitoring.

    Designed for tenants with 10,000–100,000+ sites. Parallel processing is used for
    per-site detail collection. The CSV for each dataset is written as sites are
    processed (streaming), so partial results are available even if the run is interrupted.

.PARAMETER TenantAdminUrl
    Full URL of the SharePoint admin centre.
    Example: https://contoso-admin.sharepoint.com

.PARAMETER TenantName
    Short display name for the tenant (used in report headers and file names).
    Example: contoso

.PARAMETER Tenant
    Tenant identifier for app-based authentication.
    Accepts the .onmicrosoft.com domain (e.g. 'contoso.onmicrosoft.com')
    or the Azure AD Tenant GUID.

.PARAMETER ClientId
    App Registration Client ID (GUID). Required for app-based authentication.

.PARAMETER CertificatePath
    Full path to the PFX certificate file. Required for app-based authentication.

.PARAMETER CertificatePassword
    PFX password as a SecureString. Omit if the PFX file has no password.

.PARAMETER Interactive
    Use interactive browser-based authentication instead of app-based auth.
    Intended for development/testing. App-based auth is recommended for scheduled runs.

.PARAMETER OutputFolder
    Directory where all report files are saved. Created if it does not exist.
    Default: .\Output

.PARAMETER LargeFileSizeMB
    Files larger than this threshold (MB) are included in the Large Files report.
    Default: 100

.PARAMETER TopN
    Report on the N largest sites by storage (sorted descending). 0 = all sites.
    Default: 1000

.PARAMETER ThrottleLimit
    Number of parallel threads for per-site data collection.
    Default: 10. Reduce if you experience throttling errors.

.PARAMETER IncludeOneDrive
    Include personal OneDrive for Business sites. Default: false.

.PARAMETER IncludeWorkpoint
    Include sites with Workpoint templates. Default: false.

.PARAMETER IncludeDetailedFileScan
    Scan each library for files exceeding LargeFileSizeMB. Significantly increases
    runtime on large tenants. Default: false.

.PARAMETER IncludeRecycleBin
    Collect 1st and 2nd stage recycle bin statistics per site. Adds to runtime.
    Default: false.

.PARAMETER ExcludeSystemLibraries
    Exclude well-known SharePoint system libraries from library inventory.
    Default: false.

.PARAMETER SiteFilter
    Wildcard URL filter to restrict which sites are processed.
    Example: '*finance*'

.PARAMETER MaxSites
    Hard limit on how many sites to process (for testing). 0 = respect TopN only.

.PARAMETER CompareTo
    Path to a previous SPStorageReport_*.csv for growth/decline comparison output.

.PARAMETER ExportJson
    Also export each dataset as a JSON file alongside the CSV.

.EXAMPLE
    # App-based auth — production run, no PFX password (matches your setup)
    .\Start-SPOReport.ps1 `
        -TenantAdminUrl  "https://contoso-admin.sharepoint.com" `
        -TenantName      "contoso" `
        -Tenant          "contoso.onmicrosoft.com" `
        -ClientId        "yyyyyyyy-yyyy-yyyy-yyyy-yyyyyyyyyyyy" `
        -CertificatePath "C:\Users\User\OneDrive\Documents\MyScripts\Sharepoint\PnP.PowerShell.pfx" `
        -OutputFolder    "C:\Reports\SPO" `
        -TopN            1000

.EXAMPLE
    # App-based auth — PFX with password
    $pwd = Read-Host "Certificate password" -AsSecureString
    .\Start-SPOReport.ps1 `
        -TenantAdminUrl      "https://contoso-admin.sharepoint.com" `
        -TenantName          "contoso" `
        -Tenant              "contoso.onmicrosoft.com" `
        -ClientId            "yyyyyyyy-yyyy-yyyy-yyyy-yyyyyyyyyyyy" `
        -CertificatePath     "C:\Certs\SPOReport.pfx" `
        -CertificatePassword $pwd `
        -OutputFolder        "C:\Reports\SPO"

.EXAMPLE
    # Full scan with recycle bin and large file detection
    .\Start-SPOReport.ps1 `
        -TenantAdminUrl  "https://contoso-admin.sharepoint.com" `
        -TenantName      "contoso" `
        -Tenant          "contoso.onmicrosoft.com" `
        -ClientId        "..." `
        -CertificatePath ".\PnP.PowerShell.pfx" `
        -IncludeRecycleBin -IncludeDetailedFileScan -LargeFileSizeMB 50 `
        -ExportJson

.EXAMPLE
    # Interactive auth — quick test limited to 20 sites
    .\Start-SPOReport.ps1 `
        -TenantAdminUrl "https://contoso-admin.sharepoint.com" `
        -TenantName     "contoso" `
        -Interactive    `
        -MaxSites       20 `
        -OutputFolder   "C:\Temp\SPOTest"

.EXAMPLE
    # Compare today's run against yesterday's storage CSV
    .\Start-SPOReport.ps1 ... -CompareTo "C:\Reports\SPO\SPStorageReport_2025-06-09.csv"

.NOTES
    Required Azure App Registration permissions:
      SharePoint:  Sites.FullControl.All
      Graph:       Sites.Read.All
      Graph:       Group.Read.All (optional — for Teams-connected detection)

    The certificate must be uploaded to the App Registration in Entra ID.
    PnP.PowerShell module: Install-Module PnP.PowerShell -Scope CurrentUser
#>

[CmdletBinding(DefaultParameterSetName = 'AppAuth')]
param(
    [Parameter(Mandatory)]
    [string]$TenantAdminUrl,

    [Parameter(Mandatory)]
    [string]$TenantName,

    # App-based authentication parameters
    [Parameter(Mandatory, ParameterSetName = 'AppAuth')]
    [string]$Tenant,              # e.g. 'contoso.onmicrosoft.com' or a tenant GUID

    [Parameter(Mandatory, ParameterSetName = 'AppAuth')]
    [string]$ClientId,

    [Parameter(Mandatory, ParameterSetName = 'AppAuth')]
    [string]$CertificatePath,

    [Parameter(ParameterSetName = 'AppAuth')]
    [SecureString]$CertificatePassword,   # optional — omit if PFX has no password

    # Interactive authentication
    [Parameter(Mandatory, ParameterSetName = 'Interactive')]
    [switch]$Interactive,

    # Report scope
    [string]$OutputFolder        = '.\Output',
    [int]   $LargeFileSizeMB    = 100,
    [int]   $TopN               = 1000,
    [int]   $ThrottleLimit      = 10,

    # Switches
    [switch]$IncludeOneDrive,
    [switch]$IncludeWorkpoint,
    [switch]$IncludeDetailedFileScan,
    [switch]$IncludeRecycleBin,
    [switch]$ExcludeSystemLibraries,
    [switch]$ExportJson,

    # Filters
    [string]$SiteFilter,
    [int]   $MaxSites    = 0,

    # Comparison
    [string]$CompareTo
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$startTime = Get-Date

# ── Resolve output folder ──────────────────────────────────────────────────────
if (-not (Test-Path $OutputFolder)) {
    New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null
}
$resolvedOutput = (Resolve-Path $OutputFolder).Path

$dateStamp  = Get-Date -Format 'yyyy-MM-dd'
$timeStamp  = Get-Date -Format 'yyyyMMdd_HHmmss'
$logFile    = Join-Path $resolvedOutput "SPOReport_$timeStamp.log"

# ── Script-level log path (picked up by Write-Log without explicit param) ─────
$Script:LogFilePath = $logFile

# ── Dot-source all helper functions ───────────────────────────────────────────
$functionsPath = Join-Path $PSScriptRoot 'Functions'
$functionFiles = @(
    'Write-Log.ps1',
    'Connect-SPOReporting.ps1',
    'Get-SiteInventory.ps1',
    'Get-LibraryInventory.ps1',
    'Get-VersionAnalysis.ps1',
    'Get-LargeFiles.ps1',
    'Get-RecycleBinData.ps1',
    'Get-GovernanceAnalysis.ps1',
    'Export-ReportData.ps1',
    'New-HTMLDashboard.ps1'
)

foreach ($file in $functionFiles) {
    $fullPath = Join-Path $functionsPath $file
    if (-not (Test-Path $fullPath)) {
        Write-Error "Required function file not found: $fullPath"
        exit 1
    }
    . $fullPath
}

# ── Output file paths ──────────────────────────────────────────────────────────
$csvSites      = Join-Path $resolvedOutput "SPSites_$dateStamp.csv"
$csvLibraries  = Join-Path $resolvedOutput "SPLibraries_$dateStamp.csv"
$csvVersions   = Join-Path $resolvedOutput "SPVersionRisk_$dateStamp.csv"
$csvLargeFiles = Join-Path $resolvedOutput "SPLargeFiles_$dateStamp.csv"
$csvGovernance = Join-Path $resolvedOutput "SPGovernance_$dateStamp.csv"
$csvRecycleBin = Join-Path $resolvedOutput "SPRecycleBin_$dateStamp.csv"
$csvStorage    = Join-Path $resolvedOutput "SPStorageReport_$dateStamp.csv"
$htmlReport    = Join-Path $resolvedOutput "SPODashboard_$dateStamp.html"
$exportFormat  = if ($ExportJson) { 'Both' } else { 'CSV' }

# ── Run counters (updated throughout) ─────────────────────────────────────────
$counters = [hashtable]::Synchronized(@{
    SitesScanned   = 0
    LibrariesFound = 0
    LargeFilesFound = 0
    ErrorCount     = 0
    WarningCount   = 0
})
$allWarnings    = [System.Collections.Concurrent.ConcurrentBag[string]]::new()
$exportedFiles  = [System.Collections.Generic.List[string]]::new()

Write-Log "SharePoint Online Governance Report — $TenantName" 'SECTION'
Write-Log "Output folder : $resolvedOutput"
Write-Log "Log file      : $logFile"
Write-Log "TopN          : $TopN"
Write-Log "ThrottleLimit : $ThrottleLimit"

# ═══════════════════════════════════════════════════════════════════════════════
# PHASE 1 — Connect to Admin and collect site inventory
# ═══════════════════════════════════════════════════════════════════════════════
Write-Log 'Phase 1: Connect to SharePoint Admin and enumerate sites' 'SECTION'

$connectParams = @{ Url = $TenantAdminUrl }
if ($Interactive) {
    $connectParams['Interactive'] = $true
}
else {
    $connectParams['Tenant']            = $Tenant
    $connectParams['ClientId']        = $ClientId
    $connectParams['CertificatePath'] = $CertificatePath
    if ($CertificatePassword) {
        $connectParams['CertificatePassword'] = $CertificatePassword
    }
}

if (-not (Connect-SPOReporting @connectParams)) {
    Write-Log 'Cannot continue without admin connection. Exiting.' 'ERROR'
    exit 1
}

$siteInventory = Get-SiteInventory `
    -IncludeOneDrive:$IncludeOneDrive `
    -IncludeWorkpoint:$IncludeWorkpoint `
    -SiteFilter $SiteFilter `
    -MaxSites $MaxSites `
    -ReportDate $dateStamp

if ($siteInventory.Count -eq 0) {
    Write-Log 'No sites returned from inventory. Check filters and permissions. Exiting.' 'ERROR'
    exit 1
}

# Respect TopN — already sorted by storage descending
if ($TopN -gt 0 -and $siteInventory.Count -gt $TopN) {
    Write-Log "Limiting to top $TopN sites by storage (TopN parameter)"
    $sitesToProcess = $siteInventory | Select-Object -First $TopN
}
else {
    $sitesToProcess = $siteInventory
}

# ═══════════════════════════════════════════════════════════════════════════════
# PHASE 2 — Per-site parallel data collection
# ═══════════════════════════════════════════════════════════════════════════════
Write-Log "Phase 2: Per-site detail collection ($($sitesToProcess.Count) sites, $ThrottleLimit threads)" 'SECTION'

# Mutexes for thread-safe streaming CSV writes
$mutexLib  = [System.Threading.Mutex]::new($false, "SPO_LibMutex_$timeStamp")
$mutexVer  = [System.Threading.Mutex]::new($false, "SPO_VerMutex_$timeStamp")
$mutexLF   = [System.Threading.Mutex]::new($false, "SPO_LFMutex_$timeStamp")
$mutexRB   = [System.Threading.Mutex]::new($false, "SPO_RBMutex_$timeStamp")
$mutexStor = [System.Threading.Mutex]::new($false, "SPO_StorMutex_$timeStamp")

# Convert SecureString to plain text for inter-runspace transfer (app auth only).
# Only done when a password was actually supplied. Plain text is held in memory
# for this script's lifetime only and never written to disk.
$certPasswordPlain = if (-not $Interactive -and $CertificatePassword) {
    [System.Runtime.InteropServices.Marshal]::PtrToStringAuto(
        [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($CertificatePassword)
    )
}
else { $null }

$syncCounters = [hashtable]::Synchronized(@{ Done = 0; Total = $sitesToProcess.Count })

$perSiteResults = $sitesToProcess | ForEach-Object -Parallel {
    $site           = $_
    $fnPath         = $using:functionsPath
    $reportDate     = $using:dateStamp
    $doFileScan     = $using:IncludeDetailedFileScan
    $doRecycleBin   = $using:IncludeRecycleBin
    $exclSysLibs    = $using:ExcludeSystemLibraries
    $largeFileMB    = $using:LargeFileSizeMB
    $isInteractive  = $using:Interactive
    $tenant         = $using:Tenant
    $clientId       = $using:ClientId
    $certPath       = $using:CertificatePath
    $certPwdPlain   = $using:certPasswordPlain
    $csvLib         = $using:csvLibraries
    $csvVer         = $using:csvVersions
    $csvLF          = $using:csvLargeFiles
    $csvRB          = $using:csvRecycleBin
    $csvStor        = $using:csvStorage
    $mLib           = $using:mutexLib
    $mVer           = $using:mutexVer
    $mLF            = $using:mutexLF
    $mRB            = $using:mutexRB
    $mStor          = $using:mutexStor
    $syncC          = $using:syncCounters

    # Each parallel runspace needs modules and functions loaded fresh
    Import-Module PnP.PowerShell -ErrorAction SilentlyContinue -WarningAction SilentlyContinue

    . "$fnPath\Write-Log.ps1"
    . "$fnPath\Get-LibraryInventory.ps1"
    . "$fnPath\Get-VersionAnalysis.ps1"
    . "$fnPath\Get-LargeFiles.ps1"
    . "$fnPath\Get-RecycleBinData.ps1"
    . "$fnPath\Export-ReportData.ps1"

    $result = [PSCustomObject]@{
        SiteUrl          = $site.SiteUrl
        SiteTitle        = $site.SiteTitle
        StorageUsedMB    = $site.StorageUsedMB
        StorageUsedGB    = $site.StorageUsedGB
        StorageQuotaMB   = $site.StorageQuotaMB
        Template         = $site.Template
        FileCount        = 0
        OwnerCount       = 0
        IsGroupConnected = $site.IsGroupConnected
        IsTeamsConnected = 'Unknown'
        SharingCapability = $site.SharingCapability
        ExternalSharingEnabled = $site.ExternalSharingEnabled
        LastContentModified = $site.LastContentModified
        IsStale          = $site.IsStale
        ReportDate       = $reportDate
        Status           = 'OK'
        Logs             = [System.Collections.Generic.List[string]]::new()
        Errors           = [System.Collections.Generic.List[string]]::new()
        Warnings         = [System.Collections.Generic.List[string]]::new()
    }

    try {
        # Connect to this site
        if ($isInteractive) {
            Connect-PnPOnline -Url $site.SiteUrl -Interactive -ErrorAction Stop -WarningAction SilentlyContinue
        }
        else {
            $pnpArgs = @{
                Url             = $site.SiteUrl
                ClientId        = $clientId
                Tenant          = $tenant
                CertificatePath = $certPath
                ErrorAction     = 'Stop'
                WarningAction   = 'SilentlyContinue'
            }
            if ($certPwdPlain) {
                $pnpArgs['CertificatePassword'] = ConvertTo-SecureString $certPwdPlain -AsPlainText -Force
            }
            Connect-PnPOnline @pnpArgs
        }

        # --- Site usage: file count + accurate storage ---
        try {
            $siteObj = Get-PnPSite -Includes Usage -ErrorAction Stop
            $result.FileCount = $siteObj.Usage.FileCount
            if ($siteObj.Usage.StorageBytes -gt 0) {
                $result.StorageUsedMB = [math]::Round($siteObj.Usage.StorageBytes / 1MB, 2)
                $result.StorageUsedGB = [math]::Round($siteObj.Usage.StorageBytes / 1GB, 3)
            }
        }
        catch { $result.Warnings.Add("Could not read site Usage: $($_.Exception.Message)") }

        # --- Site owners / admins ---
        try {
            $admins = Get-PnPSiteCollectionAdmin -ErrorAction Stop
            $result.OwnerCount = ($admins | Measure-Object).Count
            if ($result.OwnerCount -eq 0) {
                $result.Warnings.Add("No site collection admins detected")
            }
        }
        catch { $result.Warnings.Add("Could not read site admins: $($_.Exception.Message)") }

        # --- Library inventory ---
        $libResult = Get-LibraryInventory -SiteUrl $site.SiteUrl `
            -ExcludeSystemLibraries:$exclSysLibs -ReportDate $reportDate

        foreach ($lib in $libResult.Libraries) {
            Append-ReportRow -Row $lib -FilePath $csvLib -Mutex $mLib
        }
        foreach ($w in $libResult.Warnings) { $result.Warnings.Add($w) }

        # --- Version analysis ---
        $verData = Get-VersionAnalysis -SiteUrl $site.SiteUrl -ReportDate $reportDate
        foreach ($v in $verData) {
            Append-ReportRow -Row $v -FilePath $csvVer -Mutex $mVer
        }

        # --- Large files (optional) ---
        if ($doFileScan) {
            $lfData = Get-LargeFiles -SiteUrl $site.SiteUrl -ThresholdMB $largeFileMB `
                -ExcludeSystemLibraries:$exclSysLibs -ReportDate $reportDate
            foreach ($lf in $lfData) {
                Append-ReportRow -Row $lf -FilePath $csvLF -Mutex $mLF
            }
        }

        # --- Recycle bin (optional) ---
        if ($doRecycleBin) {
            $rbData = Get-RecycleBinData -SiteUrl $site.SiteUrl -ReportDate $reportDate
            foreach ($rb in $rbData) {
                Append-ReportRow -Row $rb -FilePath $csvRB -Mutex $mRB
            }
        }

        $result.Status = 'OK'
        $result.Logs.Add("Completed OK — FileCount=$($result.FileCount) Owners=$($result.OwnerCount)")
    }
    catch {
        $result.Status = "Error: $($_.Exception.Message)"
        $result.Errors.Add($_.Exception.Message)
    }
    finally {
        Disconnect-PnPOnline -ErrorAction SilentlyContinue
    }

    # Stream storage summary row
    $storRow = [PSCustomObject]@{
        ReportDate      = $result.ReportDate
        SiteTitle       = $result.SiteTitle
        SiteUrl         = $result.SiteUrl
        Template        = $result.Template
        StorageUsedMB   = $result.StorageUsedMB
        StorageUsedGB   = $result.StorageUsedGB
        StorageQuotaMB  = $result.StorageQuotaMB
        FileCount       = $result.FileCount
        OwnerCount      = $result.OwnerCount
        IsGroupConnected = $result.IsGroupConnected
        SharingCapability = $result.SharingCapability
        IsStale         = $result.IsStale
        Status          = $result.Status
    }
    Append-ReportRow -Row $storRow -FilePath $csvStor -Mutex $mStor

    # Progress
    $done = [System.Threading.Interlocked]::Increment([ref]($syncC.Done))
    $pct  = [math]::Round(($done / $syncC.Total) * 100, 1)
    Write-Host ("  [{0,4}/{1}] {2,5}% | {3} | {4}" -f $done, $syncC.Total, $pct, $result.Status.PadRight(5), $site.SiteUrl) `
        -ForegroundColor (if ($result.Status -eq 'OK') { 'Cyan' } else { 'Red' })

    $result

} -ThrottleLimit $ThrottleLimit

Write-Log "Per-site parallel phase complete." 'SUCCESS'

# ── Collect final counters from results ────────────────────────────────────────
foreach ($r in $perSiteResults) {
    $counters.SitesScanned++
    if ($r.Status -ne 'OK') { $counters.ErrorCount++ }
    $counters.WarningCount += $r.Warnings.Count
    foreach ($w in $r.Warnings) { $allWarnings.Add($w) }
}

# Read back streamed data for HTML generation
$libraryData  = if (Test-Path $csvLibraries)  { @(Import-Csv $csvLibraries)  } else { @() }
$versionData  = if (Test-Path $csvVersions)   { @(Import-Csv $csvVersions)   } else { @() }
$largeFiles   = if (Test-Path $csvLargeFiles) { @(Import-Csv $csvLargeFiles) } else { @() }
$recycleBin   = if (Test-Path $csvRecycleBin) { @(Import-Csv $csvRecycleBin) } else { @() }
$storageData  = if (Test-Path $csvStorage)    { @(Import-Csv $csvStorage)    } else { @() }

$counters.LibrariesFound  = $libraryData.Count
$counters.LargeFilesFound = $largeFiles.Count

# Merge enriched site data back into inventory (FileCount, OwnerCount, etc.)
$siteMap = @{}
foreach ($r in $perSiteResults) { $siteMap[$r.SiteUrl] = $r }

$enrichedInventory = $sitesToProcess | ForEach-Object {
    $s = $_
    if ($siteMap.ContainsKey($s.SiteUrl)) {
        $e = $siteMap[$s.SiteUrl]
        $s.FileCount     = $e.FileCount
        $s.OwnerCount    = $e.OwnerCount
        $s.StorageUsedMB = $e.StorageUsedMB
        $s.StorageUsedGB = $e.StorageUsedGB
        $s.Status        = $e.Status
    }
    $s
}

# ═══════════════════════════════════════════════════════════════════════════════
# PHASE 3 — Governance analysis (post-processing, single-threaded)
# ═══════════════════════════════════════════════════════════════════════════════
Write-Log 'Phase 3: Governance analysis' 'SECTION'

$governanceData = Get-GovernanceAnalysis `
    -SiteInventory   $enrichedInventory `
    -LibraryInventory $libraryData `
    -VersionData      $versionData `
    -ReportDate       $dateStamp

# ═══════════════════════════════════════════════════════════════════════════════
# PHASE 4 — Export all datasets
# ═══════════════════════════════════════════════════════════════════════════════
Write-Log 'Phase 4: Exporting datasets' 'SECTION'

$exportedFiles.AddRange(@(Export-ReportDataset -Data $enrichedInventory -FilePath $csvSites     -Format $exportFormat -DatasetName 'Sites'))
$exportedFiles.AddRange(@(Export-ReportDataset -Data $libraryData       -FilePath $csvLibraries -Format $exportFormat -DatasetName 'Libraries'))
$exportedFiles.AddRange(@(Export-ReportDataset -Data $versionData       -FilePath $csvVersions  -Format $exportFormat -DatasetName 'Version Risk'))
$exportedFiles.AddRange(@(Export-ReportDataset -Data $governanceData    -FilePath $csvGovernance -Format $exportFormat -DatasetName 'Governance'))

if ($largeFiles.Count -gt 0) {
    $exportedFiles.AddRange(@(Export-ReportDataset -Data $largeFiles -FilePath $csvLargeFiles -Format $exportFormat -DatasetName 'Large Files'))
}
if ($recycleBin.Count -gt 0) {
    $exportedFiles.AddRange(@(Export-ReportDataset -Data $recycleBin -FilePath $csvRecycleBin -Format $exportFormat -DatasetName 'Recycle Bin'))
}

# Storage report is already written streaming — just note the path
if (Test-Path $csvStorage) { $exportedFiles.Add($csvStorage) }

# ═══════════════════════════════════════════════════════════════════════════════
# PHASE 5 — Optional comparison report
# ═══════════════════════════════════════════════════════════════════════════════
if ($CompareTo -and (Test-Path $CompareTo)) {
    Write-Log "Phase 5: Generating comparison report against: $CompareTo" 'SECTION'
    try {
        $prevData    = Import-Csv $CompareTo
        $currentData = $enrichedInventory

        $compPath = Join-Path $resolvedOutput "SPComparison_$dateStamp.csv"
        $compData = foreach ($curr in $currentData) {
            $prev = $prevData | Where-Object SiteUrl -eq $curr.SiteUrl
            [PSCustomObject]@{
                SiteTitle          = $curr.SiteTitle
                SiteUrl            = $curr.SiteUrl
                CurrentStorageGB   = $curr.StorageUsedGB
                PreviousStorageGB  = if ($prev) { $prev.StorageUsedGB } else { 'New' }
                StorageDeltaGB     = if ($prev) { [math]::Round([double]$curr.StorageUsedGB - [double]$prev.StorageUsedGB, 3) } else { 'New' }
                CurrentFileCount   = $curr.FileCount
                PreviousFileCount  = if ($prev) { $prev.FileCount } else { 'New' }
                FileCountDelta     = if ($prev) { [int]$curr.FileCount - [int]$prev.FileCount } else { 'New' }
                CurrentReportDate  = $dateStamp
                PreviousReportDate = if ($prev) { $prev.ReportDate } else { 'N/A' }
            }
        }

        $compData | Export-Csv -Path $compPath -NoTypeInformation -Encoding UTF8 -Force
        $exportedFiles.Add($compPath)
        Write-Log "Comparison report saved: $compPath" 'SUCCESS'

        # Console preview — top 10 growers
        Write-Log '--- Top 10 sites by storage growth ---'
        $compData |
            Where-Object { $_.StorageDeltaGB -notin @('New', 'N/A') } |
            Sort-Object { [double]$_.StorageDeltaGB } -Descending |
            Select-Object -First 10 |
            Format-Table SiteTitle, CurrentStorageGB, PreviousStorageGB, StorageDeltaGB, FileCountDelta -AutoSize
    }
    catch {
        Write-Log "Comparison report failed: $($_.Exception.Message)" 'ERROR'
    }
}

# ═══════════════════════════════════════════════════════════════════════════════
# PHASE 6 — HTML Dashboard
# ═══════════════════════════════════════════════════════════════════════════════
Write-Log 'Phase 6: Generating HTML dashboard' 'SECTION'

$duration = (Get-Date) - $startTime
$runSummary = @{
    TenantName     = $TenantName
    ReportDate     = $dateStamp
    Duration       = "$([math]::Floor($duration.TotalMinutes))m $($duration.Seconds)s"
    SitesScanned   = $counters.SitesScanned
    LibrariesFound = $counters.LibrariesFound
    LargeFilesFound = $counters.LargeFilesFound
    ErrorCount     = $counters.ErrorCount
    WarningCount   = $counters.WarningCount
}

$htmlOut = New-HTMLDashboard `
    -OutputPath       $htmlReport `
    -TenantName       $TenantName `
    -ReportDate       $dateStamp `
    -SiteInventory    $enrichedInventory `
    -LibraryInventory $libraryData `
    -VersionData      $versionData `
    -LargeFiles       $largeFiles `
    -GovernanceData   $governanceData `
    -RecycleBinData   $recycleBin `
    -RunSummary       $runSummary

if ($htmlOut) { $exportedFiles.Add($htmlOut) }
$exportedFiles.Add($logFile)

# ── Log any warnings collected during the run ──────────────────────────────────
if ($allWarnings.Count -gt 0) {
    Write-Log "Warnings collected during run ($($allWarnings.Count) total):" 'WARN'
    $allWarnings | Select-Object -Unique | ForEach-Object { Write-Log "  - $_" 'WARN' }
}

# ═══════════════════════════════════════════════════════════════════════════════
# FINAL CONSOLE SUMMARY
# ═══════════════════════════════════════════════════════════════════════════════
Write-ConsoleSummary -RunSummary $runSummary -ExportedFiles $exportedFiles.ToArray()
