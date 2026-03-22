function Get-GovernanceAnalysis {
    <#
    .SYNOPSIS
        Evaluates governance risk across all sites based on the site inventory,
        library data, and version analysis results.
    .PARAMETER SiteInventory
        Array of site objects returned by Get-SiteInventory (enriched by per-site phase).
    .PARAMETER LibraryInventory
        Array of library objects returned by Get-LibraryInventory.
    .PARAMETER VersionData
        Array of version analysis objects returned by Get-VersionAnalysis.
    .PARAMETER ReportDate
        Report date string (yyyy-MM-dd). Defaults to today.
    .OUTPUTS
        [PSCustomObject[]] - One governance summary row per site.
    .NOTES
        Risk levels: High, Medium, Low.
        Flags are cumulative — a site can have multiple flags.

        Governance flags checked:
          - External sharing enabled (Medium/High depending on capability)
          - No site owners or admins detected
          - Only one owner (single point of failure)
          - Site stale (no content modification in 90+ days)
          - Large storage with no quota set
          - Libraries with high version risk
          - Non-group-connected sites (orphaned classic sites)
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [PSCustomObject[]]$SiteInventory,

        [PSCustomObject[]]$LibraryInventory = @(),

        [PSCustomObject[]]$VersionData = @(),

        [string]$ReportDate = (Get-Date -Format 'yyyy-MM-dd')
    )

    Write-Log 'Running governance analysis across all sites' 'SECTION'

    $results = [System.Collections.Generic.List[PSCustomObject]]::new()

    foreach ($site in $SiteInventory) {
        $flags     = [System.Collections.Generic.List[string]]::new()
        $riskLevel = 'Low'

        # --- External Sharing ---
        if ($site.ExternalSharingEnabled) {
            switch ($site.SharingCapability) {
                'ExternalUserAndGuestSharing' {
                    $riskLevel = 'High'
                    $flags.Add('External sharing: anyone with link (anonymous)')
                }
                'ExistingExternalUserSharingOnly' {
                    if ($riskLevel -ne 'High') { $riskLevel = 'High' }
                    $flags.Add('External sharing: existing external users')
                }
                'ExternalUserSharingOnly' {
                    if ($riskLevel -eq 'Low') { $riskLevel = 'Medium' }
                    $flags.Add('External sharing: authenticated external users only')
                }
                default {
                    if ($riskLevel -eq 'Low') { $riskLevel = 'Medium' }
                    $flags.Add("External sharing enabled ($($site.SharingCapability))")
                }
            }
        }

        # --- Owner count ---
        if ($site.OwnerCount -eq 0) {
            $riskLevel = 'High'
            $flags.Add('No site owners or admins detected')
        }
        elseif ($site.OwnerCount -eq 1) {
            if ($riskLevel -eq 'Low') { $riskLevel = 'Medium' }
            $flags.Add('Only one owner — single point of failure')
        }

        # --- Stale site ---
        if ($site.IsStale) {
            if ($riskLevel -eq 'Low') { $riskLevel = 'Medium' }
            $flags.Add("Site stale — no content change since $($site.LastContentModified?.ToString('yyyy-MM-dd'))")
        }

        # --- Large site with no quota ---
        if ($site.StorageUsedGB -gt 100 -and $site.StorageQuotaMB -eq 0) {
            if ($riskLevel -eq 'Low') { $riskLevel = 'Medium' }
            $flags.Add("Large site ($($site.StorageUsedGB) GB) with no storage quota configured")
        }

        # --- Version risk from library analysis ---
        $highVersionLibs = @($VersionData | Where-Object {
            $_.SiteUrl -eq $site.SiteUrl -and $_.VersionRiskLevel -eq 'High'
        })
        if ($highVersionLibs.Count -gt 0) {
            if ($riskLevel -ne 'High') { $riskLevel = 'Medium' }
            $flags.Add("$($highVersionLibs.Count) library/libraries with HIGH version storage risk")
        }

        # --- Non-group-connected classic sites ---
        if (-not $site.IsGroupConnected -and $site.Template -notlike 'SITEPAGEPUBLISHING*') {
            $flags.Add('Classic site — not connected to a Microsoft 365 Group')
        }

        $results.Add([PSCustomObject]@{
            ReportDate            = $ReportDate
            SiteTitle             = $site.SiteTitle
            SiteUrl               = $site.SiteUrl
            OverallRiskLevel      = $riskLevel
            FlagCount             = $flags.Count
            Flags                 = ($flags -join ' | ')
            SharingCapability     = $site.SharingCapability
            ExternalSharingEnabled = $site.ExternalSharingEnabled
            OwnerCount            = $site.OwnerCount
            IsStale               = $site.IsStale
            LastContentModified   = $site.LastContentModified
            StorageUsedGB         = $site.StorageUsedGB
            StorageQuotaMB        = $site.StorageQuotaMB
            IsGroupConnected      = $site.IsGroupConnected
            HighVersionRiskLibs   = $highVersionLibs.Count
        })
    }

    $highCount   = ($results | Where-Object OverallRiskLevel -eq 'High').Count
    $mediumCount = ($results | Where-Object OverallRiskLevel -eq 'Medium').Count
    Write-Log "Governance analysis complete. High: $highCount  Medium: $mediumCount  Low: $($results.Count - $highCount - $mediumCount)" 'SUCCESS'

    return $results.ToArray()
}
