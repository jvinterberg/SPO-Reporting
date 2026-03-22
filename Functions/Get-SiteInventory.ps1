function Get-SiteInventory {
    <#
    .SYNOPSIS
        Retrieves all SharePoint site collections from the tenant admin centre and
        returns a structured inventory, sorted by storage usage descending.
    .PARAMETER IncludeOneDrive
        Include personal OneDrive for Business sites.
    .PARAMETER IncludeWorkpoint
        Include sites with a Workpoint template.
    .PARAMETER SiteFilter
        Wildcard URL filter to limit which sites are included (e.g. '*contoso*').
    .PARAMETER MaxSites
        If set, limits the inventory to the N largest sites by storage.
    .PARAMETER StaleThresholdDays
        Number of days without content modification before a site is flagged as stale.
        Default: 90.
    .PARAMETER ReportDate
        Report date string (yyyy-MM-dd). Defaults to today.
    .OUTPUTS
        [PSCustomObject[]] - One object per site.
    #>
    [CmdletBinding()]
    param(
        [switch]$IncludeOneDrive,
        [switch]$IncludeWorkpoint,
        [string]$SiteFilter,
        [int]$MaxSites = 0,
        [int]$StaleThresholdDays = 90,
        [string]$ReportDate = (Get-Date -Format 'yyyy-MM-dd')
    )

    Write-Log 'Fetching tenant site collection inventory' 'SECTION'
    Write-Log 'This may take several minutes for large tenants with 10,000+ sites...' 'WARN'

    try {
        $allSites = Get-PnPTenantSite -IncludeOneDriveSites:$IncludeOneDrive -Detailed -ErrorAction Stop
        Write-Log "Raw site count from tenant admin: $($allSites.Count)"
    }
    catch {
        Write-Log "Critical error fetching site list: $($_.Exception.Message)" 'ERROR'
        return @()
    }

    $staleDate = (Get-Date).AddDays(-$StaleThresholdDays)

    $filtered = $allSites | Where-Object {
        # Always exclude redirect placeholder sites
        $_.Template -ne 'REDIRECTSITE#0' -and
        # Belt-and-suspenders: skip personal OneDrive URLs unless requested
        ($IncludeOneDrive -or $_.Url -notlike '*-my.sharepoint.com/personal/*') -and
        # Optionally skip Workpoint templates
        ($IncludeWorkpoint -or $_.Template -notlike 'WORKPOINT*') -and
        # Optional URL wildcard filter
        (-not $SiteFilter -or $_.Url -like $SiteFilter)
    }

    Write-Log "Sites after filtering: $($filtered.Count)"

    $inventory = foreach ($site in $filtered) {
        $isGroupConnected = (
            $site.GroupId -and
            $site.GroupId.ToString() -ne '00000000-0000-0000-0000-000000000000'
        )

        $lastModified = $site.LastContentModifiedDate
        $isStale      = ($lastModified -ne [DateTime]::MinValue -and $lastModified -lt $staleDate)

        [PSCustomObject]@{
            ReportDate          = $ReportDate
            SiteTitle           = $site.Title
            SiteUrl             = $site.Url
            Template            = $site.Template
            StorageUsedMB       = $site.StorageUsageCurrent
            StorageUsedGB       = [math]::Round($site.StorageUsageCurrent / 1024, 3)
            StorageQuotaMB      = $site.StorageQuota
            LastContentModified = if ($lastModified -ne [DateTime]::MinValue) { $lastModified } else { $null }
            IsStale             = $isStale
            IsGroupConnected    = $isGroupConnected
            GroupId             = $site.GroupId
            # Teams connectivity requires Graph API - populated as Unknown here.
            # See README: requires Group.Read.All and a Graph call to /groups/{id}/team
            IsTeamsConnected    = 'Unknown'
            SharingCapability   = $site.SharingCapability
            ExternalSharingEnabled = ($site.SharingCapability -ne 'Disabled')
            # These fields are enriched in the parallel per-site phase
            FileCount           = 0
            OwnerCount          = 0
            Status              = 'Pending'
        }
    }

    # Sort by storage descending; limit if MaxSites is set
    $sorted = $inventory | Sort-Object StorageUsedMB -Descending

    if ($MaxSites -gt 0) {
        Write-Log "MaxSites=$MaxSites applied — reporting on the $MaxSites largest sites only" 'WARN'
        $sorted = $sorted | Select-Object -First $MaxSites
    }

    Write-Log "Site inventory ready. Sites to process: $($sorted.Count)" 'SUCCESS'
    return @($sorted)
}
