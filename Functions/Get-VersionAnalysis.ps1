function Get-VersionAnalysis {
    <#
    .SYNOPSIS
        Analyses versioning settings across all document libraries on the connected site
        and assigns a risk level for potential version storage sprawl.
    .PARAMETER SiteUrl
        URL of the site being analysed (used for output objects).
    .PARAMETER ReportDate
        Report date string (yyyy-MM-dd). Defaults to today.
    .OUTPUTS
        [PSCustomObject[]] - One row per document library with version risk assessment.
    .NOTES
        Risk levels:
          High   — Versioning on with no major version limit (unlimited storage growth)
          Medium — Version limit > 100, or minor versioning with moderate limits
          Low    — Reasonable version limits in place
          None   — Versioning disabled
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$SiteUrl,

        [string]$ReportDate = (Get-Date -Format 'yyyy-MM-dd')
    )

    $results = [System.Collections.Generic.List[PSCustomObject]]::new()

    try {
        $lists = Get-PnPList -ErrorAction Stop | Where-Object {
            $_.BaseTemplate -eq 101 -and -not $_.Hidden
        }

        foreach ($list in $lists) {
            $flags     = [System.Collections.Generic.List[string]]::new()
            $riskLevel = 'Low'

            if (-not $list.EnableVersioning) {
                $riskLevel = 'None'
                $flags.Add('Versioning is disabled')
            }
            else {
                if ($list.MajorVersionLimit -eq 0) {
                    $riskLevel = 'High'
                    $flags.Add('Unlimited major versions — storage will grow without bound')
                }
                elseif ($list.MajorVersionLimit -gt 500) {
                    $riskLevel = 'High'
                    $flags.Add("Extremely high major version limit ($($list.MajorVersionLimit))")
                }
                elseif ($list.MajorVersionLimit -gt 100) {
                    if ($riskLevel -ne 'High') { $riskLevel = 'Medium' }
                    $flags.Add("High major version limit ($($list.MajorVersionLimit))")
                }

                if ($list.EnableMinorVersions) {
                    if ($list.MajorVersionLimit -eq 0) {
                        $riskLevel = 'High'
                        $flags.Add('Minor versioning enabled with no major version cap')
                    }
                    else {
                        if ($riskLevel -eq 'Low') { $riskLevel = 'Medium' }
                        $flags.Add('Minor (draft) versioning enabled')
                    }
                }

                if ($list.ItemCount -gt 10000 -and $list.MajorVersionLimit -eq 0) {
                    $riskLevel = 'High'
                    $flags.Add("Large library ($($list.ItemCount) items) with unlimited versions — likely significant version storage")
                }
            }

            $results.Add([PSCustomObject]@{
                ReportDate             = $ReportDate
                SiteUrl                = $SiteUrl
                LibraryTitle           = $list.Title
                VersioningEnabled      = $list.EnableVersioning
                MajorVersionLimit      = $list.MajorVersionLimit
                MinorVersioningEnabled = $list.EnableMinorVersions
                ItemCount              = $list.ItemCount
                VersionRiskLevel       = $riskLevel
                RiskFlags              = ($flags -join ' | ')
                Status                 = 'OK'
            })
        }
    }
    catch {
        $results.Add([PSCustomObject]@{
            ReportDate             = $ReportDate
            SiteUrl                = $SiteUrl
            LibraryTitle           = 'ERROR'
            VersioningEnabled      = $false
            MajorVersionLimit      = 0
            MinorVersioningEnabled = $false
            ItemCount              = 0
            VersionRiskLevel       = 'Unknown'
            RiskFlags              = "Error: $($_.Exception.Message)"
            Status                 = "Error: $($_.Exception.Message)"
        })
    }

    return $results.ToArray()
}
