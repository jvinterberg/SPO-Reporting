function Get-LargeFiles {
    <#
    .SYNOPSIS
        Searches document libraries on the connected site for files exceeding a
        configurable size threshold.
    .PARAMETER SiteUrl
        URL of the site being scanned (used for output objects).
    .PARAMETER ThresholdMB
        Files larger than this value (in MB) are reported. Default: 100.
    .PARAMETER ExcludeSystemLibraries
        Skips well-known system libraries.
    .PARAMETER ReportDate
        Report date string (yyyy-MM-dd). Defaults to today.
    .OUTPUTS
        [PSCustomObject[]] - One row per file exceeding the threshold.
    .NOTES
        Uses CAML queries to avoid loading all items into memory. Capped at 500 results
        per library to avoid excessive runtime on large libraries. Increase RowLimit if
        needed.

        Must be called while connected to the target site via Connect-PnPOnline.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$SiteUrl,

        [int]$ThresholdMB = 100,

        [switch]$ExcludeSystemLibraries,

        [string]$ReportDate = (Get-Date -Format 'yyyy-MM-dd')
    )

    $systemLibraryNames = @(
        'Site Assets', 'Style Library', 'Form Templates',
        'Preservation Hold Library', 'Master Page Gallery'
    )

    $thresholdBytes = [long]$ThresholdMB * 1MB
    $results        = [System.Collections.Generic.List[PSCustomObject]]::new()

    try {
        $lists = Get-PnPList -ErrorAction Stop | Where-Object {
            $_.BaseTemplate -eq 101 -and
            -not $_.Hidden -and
            (
                -not $ExcludeSystemLibraries -or
                $_.Title -notin $systemLibraryNames
            )
        }

        foreach ($list in $lists) {
            try {
                $caml = @"
<View Scope='RecursiveAll'>
  <Query>
    <Where>
      <Gt>
        <FieldRef Name='File_x0020_Size' />
        <Value Type='Number'>$thresholdBytes</Value>
      </Gt>
    </Where>
    <OrderBy>
      <FieldRef Name='File_x0020_Size' Ascending='FALSE' />
    </OrderBy>
  </Query>
  <ViewFields>
    <FieldRef Name='FileLeafRef' />
    <FieldRef Name='FileRef' />
    <FieldRef Name='FileDirRef' />
    <FieldRef Name='File_x0020_Size' />
    <FieldRef Name='Modified' />
    <FieldRef Name='Editor' />
  </ViewFields>
  <RowLimit>500</RowLimit>
</View>
"@
                $items = Get-PnPListItem -List $list -Query $caml -ErrorAction Stop

                foreach ($item in $items) {
                    $sizeBytes = [long]$item['File_x0020_Size']
                    $sizeMB    = [math]::Round($sizeBytes / 1MB, 2)

                    $results.Add([PSCustomObject]@{
                        ReportDate  = $ReportDate
                        SiteUrl     = $SiteUrl
                        Library     = $list.Title
                        FileName    = $item['FileLeafRef']
                        FilePath    = $item['FileRef']
                        FolderPath  = $item['FileDirRef']
                        SizeMB      = $sizeMB
                        SizeGB      = [math]::Round($sizeMB / 1024, 3)
                        Modified    = $item['Modified']
                        ModifiedBy  = $item['Editor']?.LookupValue
                        Status      = 'OK'
                    })
                }
            }
            catch {
                $results.Add([PSCustomObject]@{
                    ReportDate  = $ReportDate
                    SiteUrl     = $SiteUrl
                    Library     = $list.Title
                    FileName    = 'ERROR scanning library'
                    FilePath    = ''
                    FolderPath  = ''
                    SizeMB      = 0
                    SizeGB      = 0
                    Modified    = $null
                    ModifiedBy  = ''
                    Status      = "Error: $($_.Exception.Message)"
                })
            }
        }
    }
    catch {
        # Non-fatal: log and continue
        Write-Host "  [WARN] Large file scan failed for $SiteUrl - $($_.Exception.Message)" -ForegroundColor Yellow
    }

    return $results.ToArray()
}
