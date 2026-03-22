function Get-LibraryInventory {
    <#
    .SYNOPSIS
        Enumerates all document libraries on the currently connected SharePoint site
        and returns their settings and metadata.
    .PARAMETER SiteUrl
        URL of the site being processed (used for output objects only).
    .PARAMETER ExcludeSystemLibraries
        Excludes well-known system libraries (Style Library, Site Pages, etc.).
    .PARAMETER ReportDate
        Report date string (yyyy-MM-dd). Defaults to today.
    .OUTPUTS
        Hashtable with keys: Libraries ([PSCustomObject[]]), Warnings ([string[]])
    .NOTES
        Must be called while already connected to the target site via Connect-PnPOnline.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$SiteUrl,

        [switch]$ExcludeSystemLibraries,

        [string]$ReportDate = (Get-Date -Format 'yyyy-MM-dd')
    )

    $systemLibraryNames = @(
        'Site Assets', 'Site Pages', 'Style Library', 'Form Templates',
        'Preservation Hold Library', 'Pages', 'Images', 'Master Page Gallery',
        'Web Part Gallery', 'List Template Gallery', 'Solution Gallery',
        'Theme Gallery', 'Composed Looks', 'Site Collection Documents',
        'Site Collection Images', 'Converted Forms', 'Workflow History',
        'Tasks', 'Reusable Content'
    )

    $libraries = [System.Collections.Generic.List[PSCustomObject]]::new()
    $warnings  = [System.Collections.Generic.List[string]]::new()

    try {
        $lists = Get-PnPList -ErrorAction Stop | Where-Object {
            $_.BaseTemplate -eq 101 -and  # 101 = DocumentLibrary
            -not $_.Hidden -and
            (
                -not $ExcludeSystemLibraries -or
                $_.Title -notin $systemLibraryNames
            )
        }

        foreach ($list in $lists) {
            $hasUnlimitedMajor = $list.EnableVersioning -and $list.MajorVersionLimit -eq 0

            if ($hasUnlimitedMajor) {
                $warnings.Add("[$SiteUrl] Library '$($list.Title)' has versioning enabled with no major version limit")
            }

            if ($list.EnableMinorVersions -and $list.MajorVersionLimit -eq 0) {
                $warnings.Add("[$SiteUrl] Library '$($list.Title)' has minor versioning enabled with no major version limit — high storage risk")
            }

            $libraries.Add([PSCustomObject]@{
                ReportDate             = $ReportDate
                SiteUrl                = $SiteUrl
                LibraryTitle           = $list.Title
                ItemCount              = $list.ItemCount
                # StorageSizeMB is not fetched here (requires per-file enumeration).
                # Enable -IncludeDetailedFileScan to get accurate per-library sizes.
                StorageSizeMB          = 'N/A'
                VersioningEnabled      = $list.EnableVersioning
                MajorVersionLimit      = $list.MajorVersionLimit
                MinorVersioningEnabled = $list.EnableMinorVersions
                RequireCheckout        = $list.ForceCheckout
                HasUnlimitedVersions   = $hasUnlimitedMajor
                IsHidden               = $list.Hidden
                LastModified           = $list.LastItemModifiedDate
                ListId                 = $list.Id.ToString()
                Status                 = 'OK'
            })
        }
    }
    catch {
        $libraries.Add([PSCustomObject]@{
            ReportDate             = $ReportDate
            SiteUrl                = $SiteUrl
            LibraryTitle           = 'ERROR - Could not enumerate libraries'
            ItemCount              = 0
            StorageSizeMB          = 'N/A'
            VersioningEnabled      = $false
            MajorVersionLimit      = 0
            MinorVersioningEnabled = $false
            RequireCheckout        = $false
            HasUnlimitedVersions   = $false
            IsHidden               = $false
            LastModified           = $null
            ListId                 = ''
            Status                 = "Error: $($_.Exception.Message)"
        })
    }

    return @{
        Libraries = $libraries.ToArray()
        Warnings  = $warnings.ToArray()
    }
}
