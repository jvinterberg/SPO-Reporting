function Get-RecycleBinData {
    <#
    .SYNOPSIS
        Retrieves first-stage and second-stage recycle bin statistics for the
        currently connected SharePoint site.
    .PARAMETER SiteUrl
        URL of the site (used for output objects only).
    .PARAMETER ReportDate
        Report date string (yyyy-MM-dd). Defaults to today.
    .OUTPUTS
        [PSCustomObject[]] - One summary row per site with 1st/2nd stage counts and sizes.
    .NOTES
        RowLimit is set high (100 000) to capture all items. For sites with extremely
        large recycle bins this may be slow. The function is non-fatal — errors are
        captured in the Status field.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$SiteUrl,

        [string]$ReportDate = (Get-Date -Format 'yyyy-MM-dd')
    )

    $result = [PSCustomObject]@{
        ReportDate            = $ReportDate
        SiteUrl               = $SiteUrl
        FirstStageCount       = 0
        FirstStageSizeMB      = 0
        FirstStageSizeGB      = 0
        SecondStageCount      = 0
        SecondStageSizeMB     = 0
        SecondStageSizeGB     = 0
        TotalRecycleBinCount  = 0
        TotalRecycleBinSizeMB = 0
        TotalRecycleBinSizeGB = 0
        Status                = 'OK'
    }

    try {
        $rb1 = Get-PnPRecycleBinItem -FirstStage  -RowLimit 100000 -ErrorAction SilentlyContinue
        $rb2 = Get-PnPRecycleBinItem -SecondStage -RowLimit 100000 -ErrorAction SilentlyContinue

        $rb1Count = ($rb1 | Measure-Object).Count
        $rb1Bytes = ($rb1 | Measure-Object Size -Sum).Sum ?? 0
        $rb2Count = ($rb2 | Measure-Object).Count
        $rb2Bytes = ($rb2 | Measure-Object Size -Sum).Sum ?? 0

        $result.FirstStageCount       = $rb1Count
        $result.FirstStageSizeMB      = [math]::Round($rb1Bytes / 1MB, 2)
        $result.FirstStageSizeGB      = [math]::Round($rb1Bytes / 1GB, 3)
        $result.SecondStageCount      = $rb2Count
        $result.SecondStageSizeMB     = [math]::Round($rb2Bytes / 1MB, 2)
        $result.SecondStageSizeGB     = [math]::Round($rb2Bytes / 1GB, 3)
        $result.TotalRecycleBinCount  = $rb1Count + $rb2Count
        $result.TotalRecycleBinSizeMB = [math]::Round(($rb1Bytes + $rb2Bytes) / 1MB, 2)
        $result.TotalRecycleBinSizeGB = [math]::Round(($rb1Bytes + $rb2Bytes) / 1GB, 3)
    }
    catch {
        $result.Status = "Error: $($_.Exception.Message)"
    }

    return @($result)
}
