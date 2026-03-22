function New-HTMLDashboard {
    <#
    .SYNOPSIS
        Generates a self-contained HTML governance dashboard from all report datasets.
    .PARAMETER OutputPath
        Full file path for the HTML output file.
    .PARAMETER TenantName
        Tenant display name (used in the report header).
    .PARAMETER ReportDate
        Report date string shown in the header.
    .PARAMETER SiteInventory
        Array of enriched site inventory objects.
    .PARAMETER LibraryInventory
        Array of library inventory objects.
    .PARAMETER VersionData
        Array of version analysis objects.
    .PARAMETER LargeFiles
        Array of large file objects.
    .PARAMETER GovernanceData
        Array of governance analysis objects.
    .PARAMETER RecycleBinData
        Array of recycle bin objects.
    .PARAMETER RunSummary
        Hashtable of run statistics for the summary section.
    .OUTPUTS
        [string] - Path to the generated HTML file.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$OutputPath,

        [string]$TenantName  = 'Unknown Tenant',
        [string]$ReportDate  = (Get-Date -Format 'yyyy-MM-dd'),

        [PSCustomObject[]]$SiteInventory    = @(),
        [PSCustomObject[]]$LibraryInventory = @(),
        [PSCustomObject[]]$VersionData      = @(),
        [PSCustomObject[]]$LargeFiles       = @(),
        [PSCustomObject[]]$GovernanceData   = @(),
        [PSCustomObject[]]$RecycleBinData   = @(),

        [hashtable]$RunSummary = @{}
    )

    Write-Log 'Generating HTML dashboard report...'

    # ── Helper: escape HTML special characters ─────────────────────────────────
    function fmtHtml([object]$v) {
        if ($null -eq $v) { return '' }
        [System.Security.SecurityElement]::Escape($v.ToString())
    }

    # ── Helper: build a sortable, searchable HTML table ───────────────────────
    function Build-Table {
        param([string]$Id, [PSCustomObject[]]$Rows, [string[]]$Columns)

        if (-not $Rows -or $Rows.Count -eq 0) {
            return "<p class='no-data'>No data available for this section.</p>"
        }

        $headers = ($Columns | ForEach-Object {
            "<th onclick=`"sortTbl('$Id','$_')`" title=`"Sort by $_`">$_<span class='sort-icon'>&#8597;</span></th>"
        }) -join ''

        $rowsHtml = ($Rows | ForEach-Object {
            $row = $_
            $cells = ($Columns | ForEach-Object {
                $val = $row.$_
                $class = ''

                # Colour-code risk and status columns
                if ($_ -in 'VersionRiskLevel', 'OverallRiskLevel') {
                    $class = switch ($val) {
                        'High'   { ' class="risk-high"' }
                        'Medium' { ' class="risk-medium"' }
                        'Low'    { ' class="risk-low"' }
                        'None'   { ' class="risk-none"' }
                        default  { '' }
                    }
                }
                elseif ($_ -eq 'Status' -and $val -like 'Error*') {
                    $class = ' class="risk-high"'
                }
                elseif ($_ -in 'ExternalSharingEnabled', 'HasUnlimitedVersions', 'IsStale') {
                    $class = if ($val -eq $true) { ' class="risk-medium"' } else { '' }
                }

                "<td$class>$(fmtHtml $val)</td>"
            }) -join ''
            "<tr>$cells</tr>"
        }) -join "`n"

        return @"
<div class='table-wrapper'>
  <input type='text' class='search-box' placeholder='Search...' oninput="filterTbl('$Id', this.value)" />
  <div class='scroll-x'>
    <table id='$Id' class='data-table'>
      <thead><tr>$headers</tr></thead>
      <tbody>$rowsHtml</tbody>
    </table>
  </div>
</div>
"@
    }

    # ── Helper: top-10 bar chart (pure CSS) ───────────────────────────────────
    function Build-BarChart {
        param([PSCustomObject[]]$Items, [string]$LabelProp, [string]$ValueProp, [string]$Unit = '')

        if (-not $Items -or $Items.Count -eq 0) {
            return "<p class='no-data'>No data.</p>"
        }

        $maxVal = ($Items | Measure-Object -Property $ValueProp -Maximum).Maximum
        if ($maxVal -le 0) { $maxVal = 1 }

        $bars = ($Items | Select-Object -First 10 | ForEach-Object {
            $label = fmtHtml $_.$LabelProp
            $val   = $_.$ValueProp
            $pct   = [math]::Round(($val / $maxVal) * 100, 1)
            $disp  = if ($Unit) { "$val $Unit" } else { $val }
            @"
      <div class='bar-row'>
        <div class='bar-label' title='$label'>$label</div>
        <div class='bar-track'>
          <div class='bar-fill' style='width:${pct}%'></div>
          <span class='bar-val'>$disp</span>
        </div>
      </div>
"@
        }) -join ''

        return "<div class='bar-chart'>$bars</div>"
    }

    # ── Compute summary metrics ────────────────────────────────────────────────
    $totalSites     = $SiteInventory.Count
    $totalStorageGB = [math]::Round(($SiteInventory | Measure-Object StorageUsedGB -Sum).Sum, 1)
    $totalFiles     = ($SiteInventory | Measure-Object FileCount -Sum).Sum
    $totalLibraries = $LibraryInventory.Count
    $highRiskSites  = ($GovernanceData | Where-Object OverallRiskLevel -eq 'High').Count
    $staleCount     = ($SiteInventory | Where-Object IsStale -eq $true).Count
    $errCount       = $RunSummary.ErrorCount ?? 0
    $warnCount      = $RunSummary.WarningCount ?? 0
    $totalRBSizeMB  = ($RecycleBinData | Measure-Object TotalRecycleBinSizeMB -Sum).Sum

    # ── Top-10 datasets ────────────────────────────────────────────────────────
    $top10SitesByStorage = $SiteInventory |
        Sort-Object StorageUsedGB -Descending |
        Select-Object -First 10 SiteTitle, StorageUsedGB

    $top10LibsByItems = $LibraryInventory |
        Sort-Object ItemCount -Descending |
        Select-Object -First 10 LibraryTitle, SiteUrl, ItemCount

    $top10LargeFiles = $LargeFiles |
        Sort-Object SizeMB -Descending |
        Select-Object -First 10 FileName, SiteUrl, Library, SizeMB

    $top10VersionRisk = $VersionData |
        Where-Object VersionRiskLevel -eq 'High' |
        Sort-Object ItemCount -Descending |
        Select-Object -First 10 LibraryTitle, SiteUrl, MajorVersionLimit, ItemCount

    # ── Build table HTML for each section ─────────────────────────────────────
    $siteCols = @(
        'SiteTitle','SiteUrl','Template','StorageUsedGB','StorageQuotaMB',
        'FileCount','LastContentModified','IsStale','IsGroupConnected',
        'ExternalSharingEnabled','SharingCapability','OwnerCount','Status'
    )
    $libCols = @(
        'SiteUrl','LibraryTitle','ItemCount','VersioningEnabled',
        'MajorVersionLimit','MinorVersioningEnabled','RequireCheckout',
        'HasUnlimitedVersions','LastModified','Status'
    )
    $verCols = @(
        'SiteUrl','LibraryTitle','VersioningEnabled','MajorVersionLimit',
        'MinorVersioningEnabled','ItemCount','VersionRiskLevel','RiskFlags','Status'
    )
    $lfCols  = @('SiteUrl','Library','FileName','FilePath','SizeMB','SizeGB','Modified','ModifiedBy','Status')
    $govCols = @(
        'SiteTitle','SiteUrl','OverallRiskLevel','FlagCount','Flags',
        'SharingCapability','ExternalSharingEnabled','OwnerCount','IsStale',
        'StorageUsedGB','HighVersionRiskLibs'
    )
    $rbCols  = @(
        'SiteUrl','FirstStageCount','FirstStageSizeMB','FirstStageSizeGB',
        'SecondStageCount','SecondStageSizeMB','SecondStageSizeGB',
        'TotalRecycleBinCount','TotalRecycleBinSizeMB','Status'
    )

    $tblSites     = Build-Table -Id 'tblSites'     -Rows $SiteInventory    -Columns $siteCols
    $tblLibraries = Build-Table -Id 'tblLibraries' -Rows $LibraryInventory -Columns $libCols
    $tblVersions  = Build-Table -Id 'tblVersions'  -Rows $VersionData      -Columns $verCols
    $tblLargeFiles = Build-Table -Id 'tblLargeFiles' -Rows $LargeFiles     -Columns $lfCols
    $tblGovernance = Build-Table -Id 'tblGovernance' -Rows $GovernanceData -Columns $govCols
    $tblRecycleBin = Build-Table -Id 'tblRecycleBin' -Rows $RecycleBinData -Columns $rbCols

    $chartTopSites   = Build-BarChart -Items $top10SitesByStorage -LabelProp SiteTitle  -ValueProp StorageUsedGB -Unit 'GB'
    $chartTopLibs    = Build-BarChart -Items $top10LibsByItems    -LabelProp LibraryTitle -ValueProp ItemCount   -Unit 'items'
    $chartLargeFiles = Build-BarChart -Items $top10LargeFiles     -LabelProp FileName    -ValueProp SizeMB       -Unit 'MB'

    # ── Assemble final HTML ────────────────────────────────────────────────────
    $css = @'
:root {
  --blue:   #0078d4;
  --dark:   #1a1a2e;
  --card:   #ffffff;
  --bg:     #f3f6fc;
  --border: #dde3ed;
  --text:   #333;
  --muted:  #777;
  --high:   #c0392b;
  --medium: #e67e22;
  --low:    #27ae60;
  --none:   #95a5a6;
}
* { box-sizing: border-box; margin: 0; padding: 0; }
body { font-family: "Segoe UI", Arial, sans-serif; background: var(--bg); color: var(--text); font-size: 14px; }
header { background: var(--blue); color: #fff; padding: 18px 28px; }
header h1 { font-size: 1.5em; font-weight: 600; }
header p  { font-size: .85em; opacity: .85; margin-top: 4px; }

/* Cards */
.cards { display: flex; flex-wrap: wrap; gap: 14px; padding: 20px 28px 6px; }
.card  { background: var(--card); border-radius: 8px; padding: 14px 20px; min-width: 150px;
         box-shadow: 0 1px 4px rgba(0,0,0,.1); flex: 1; }
.card h3 { font-size: .72em; text-transform: uppercase; color: var(--muted); letter-spacing: .05em; }
.card p  { font-size: 1.8em; font-weight: 700; color: var(--blue); margin-top: 4px; }
.card.warn p  { color: var(--medium); }
.card.danger p { color: var(--high); }

/* Tabs */
.tab-nav { display: flex; flex-wrap: wrap; gap: 4px; padding: 14px 28px 0; border-bottom: 2px solid var(--border); }
.tab-btn { padding: 8px 16px; border: none; border-radius: 6px 6px 0 0;
           background: #e0e8f5; cursor: pointer; font-size: .85em; color: var(--text); transition: .15s; }
.tab-btn:hover  { background: #c5d5ea; }
.tab-btn.active { background: var(--blue); color: #fff; }

/* Tab panels */
.tab-panel { display: none; padding: 20px 28px; }
.tab-panel.active { display: block; }
.tab-panel h2 { margin-bottom: 14px; color: var(--blue); font-size: 1.1em; }

/* Top-10 grid */
.top10-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(360px,1fr)); gap: 20px; margin-bottom: 20px; }
.top10-card { background: var(--card); border-radius: 8px; padding: 16px; box-shadow: 0 1px 4px rgba(0,0,0,.08); }
.top10-card h3 { font-size: .9em; color: var(--blue); margin-bottom: 12px; }

/* Bar chart */
.bar-chart   { display: flex; flex-direction: column; gap: 8px; }
.bar-row     { display: flex; align-items: center; gap: 10px; }
.bar-label   { width: 180px; font-size: .8em; white-space: nowrap; overflow: hidden;
               text-overflow: ellipsis; color: var(--text); flex-shrink: 0; }
.bar-track   { flex: 1; background: #edf1f9; border-radius: 4px; height: 22px;
               position: relative; overflow: visible; }
.bar-fill    { background: var(--blue); height: 100%; border-radius: 4px; transition: width .4s; }
.bar-val     { position: absolute; right: -60px; top: 3px; font-size: .75em; color: var(--muted); white-space: nowrap; }

/* Tables */
.table-wrapper { margin-top: 6px; }
.search-box  { padding: 7px 12px; border: 1px solid var(--border); border-radius: 6px;
               margin-bottom: 10px; width: 300px; font-size: .85em; }
.scroll-x    { overflow-x: auto; }
table.data-table { width: 100%; border-collapse: collapse; font-size: .82em; white-space: nowrap; }
table.data-table thead th {
  background: var(--blue); color: #fff; padding: 8px 12px;
  text-align: left; cursor: pointer; user-select: none; position: sticky; top: 0;
}
table.data-table thead th:hover { background: #005fa3; }
.sort-icon { margin-left: 4px; opacity: .6; font-size: .85em; }
table.data-table tbody td { padding: 6px 12px; border-bottom: 1px solid var(--border); }
table.data-table tbody tr:hover td { background: #eef4fc; }

/* Risk classes */
.risk-high   { color: var(--high);   font-weight: 600; }
.risk-medium { color: var(--medium); font-weight: 600; }
.risk-low    { color: var(--low); }
.risk-none   { color: var(--none); }
.no-data     { color: var(--muted); font-style: italic; padding: 20px 0; }

footer { text-align: center; padding: 20px; color: var(--muted); font-size: .78em; }
'@

    $js = @'
// Tab switching
function showTab(id) {
  document.querySelectorAll('.tab-panel').forEach(p => p.classList.remove('active'));
  document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
  document.getElementById(id).classList.add('active');
  document.querySelector('[data-tab="' + id + '"]').classList.add('active');
}

// Table search/filter
function filterTbl(tableId, query) {
  const q = query.toLowerCase();
  document.querySelectorAll('#' + tableId + ' tbody tr').forEach(row => {
    row.style.display = row.textContent.toLowerCase().includes(q) ? '' : 'none';
  });
}

// Column sort
const sortState = {};
function sortTbl(tableId, col) {
  const tbl  = document.getElementById(tableId);
  const rows = Array.from(tbl.querySelectorAll('tbody tr'));
  const th   = Array.from(tbl.querySelectorAll('thead th'));
  const idx  = th.findIndex(h => h.textContent.replace(/[↕↑↓]/g,'').trim() === col);
  if (idx < 0) return;

  const key = tableId + '_' + col;
  sortState[key] = !sortState[key];
  const asc = sortState[key];

  rows.sort((a, b) => {
    const av = a.cells[idx]?.textContent.trim() ?? '';
    const bv = b.cells[idx]?.textContent.trim() ?? '';
    const an = parseFloat(av);
    const bn = parseFloat(bv);
    if (!isNaN(an) && !isNaN(bn)) return asc ? an - bn : bn - an;
    return asc ? av.localeCompare(bv) : bv.localeCompare(av);
  });

  th.forEach(h => { h.querySelector('.sort-icon').innerHTML = '&#8597;'; });
  th[idx].querySelector('.sort-icon').innerHTML = asc ? '&#8593;' : '&#8595;';
  rows.forEach(r => tbl.querySelector('tbody').appendChild(r));
}

// Activate first tab on load
document.addEventListener('DOMContentLoaded', () => showTab('tabOverview'));
'@

    # Build recycle bin card only if data exists
    $rbCard = if ($RecycleBinData.Count -gt 0) {
        "<div class='card'><h3>Recycle Bin (all sites)</h3><p>$([math]::Round($totalRBSizeMB,1)) MB</p></div>"
    } else { '' }

    $rbTabBtn   = if ($RecycleBinData.Count -gt 0) { "<button class='tab-btn' data-tab='tabRecycleBin' onclick='showTab(`"tabRecycleBin`")'>Recycle Bin</button>" } else { '' }
    $rbTabPanel = if ($RecycleBinData.Count -gt 0) {
        "<div id='tabRecycleBin' class='tab-panel'><h2>Recycle Bin</h2>$tblRecycleBin</div>"
    } else { '' }

    $lfTabBtn   = if ($LargeFiles.Count -gt 0) { "<button class='tab-btn' data-tab='tabLargeFiles' onclick='showTab(`"tabLargeFiles`")'>Large Files</button>" } else { '' }
    $lfTabPanel = if ($LargeFiles.Count -gt 0) {
        "<div id='tabLargeFiles' class='tab-panel'><h2>Large Files (&gt;threshold)</h2>$tblLargeFiles</div>"
    } else { '' }

    $html = @"
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>SPO Governance Report — $TenantName — $ReportDate</title>
  <style>$css</style>
</head>
<body>

<header>
  <h1>SharePoint Online Governance Report</h1>
  <p>Tenant: <strong>$TenantName</strong> &nbsp;|&nbsp; Report date: <strong>$ReportDate</strong> &nbsp;|&nbsp; Duration: $($RunSummary.Duration)</p>
</header>

<!-- Summary Cards -->
<div class="cards">
  <div class="card"><h3>Sites Scanned</h3><p>$totalSites</p></div>
  <div class="card"><h3>Total Storage Used</h3><p>$totalStorageGB GB</p></div>
  <div class="card"><h3>Total Files</h3><p>$totalFiles</p></div>
  <div class="card"><h3>Libraries</h3><p>$totalLibraries</p></div>
  <div class="card $(if($highRiskSites -gt 0){'danger'}else{''})" ><h3>High-Risk Sites</h3><p>$highRiskSites</p></div>
  <div class="card $(if($staleCount -gt 0){'warn'}else{''})" ><h3>Stale Sites</h3><p>$staleCount</p></div>
  $rbCard
  <div class="card $(if($errCount -gt 0){'danger'}else{''})" ><h3>Errors</h3><p>$errCount</p></div>
</div>

<!-- Tab Navigation -->
<nav class="tab-nav">
  <button class="tab-btn active" data-tab="tabOverview"    onclick="showTab('tabOverview')"   >Overview</button>
  <button class="tab-btn"        data-tab="tabSites"       onclick="showTab('tabSites')"      >Sites ($totalSites)</button>
  <button class="tab-btn"        data-tab="tabLibraries"   onclick="showTab('tabLibraries')"  >Libraries ($totalLibraries)</button>
  <button class="tab-btn"        data-tab="tabVersions"    onclick="showTab('tabVersions')"   >Version Risk</button>
  $lfTabBtn
  <button class="tab-btn"        data-tab="tabGovernance"  onclick="showTab('tabGovernance')" >Governance</button>
  $rbTabBtn
</nav>

<!-- Overview Tab -->
<div id="tabOverview" class="tab-panel active">
  <h2>Top 10 Health Summary</h2>
  <div class="top10-grid">
    <div class="top10-card">
      <h3>Top 10 Sites by Storage (GB)</h3>
      $chartTopSites
    </div>
    <div class="top10-card">
      <h3>Top 10 Libraries by Item Count</h3>
      $chartTopLibs
    </div>
    <div class="top10-card">
      <h3>Top 10 Largest Files (MB)</h3>
      $chartLargeFiles
    </div>
    <div class="top10-card">
      <h3>Top 10 High Version-Risk Libraries</h3>
      $(Build-Table -Id 'tblTop10Ver' -Rows $top10VersionRisk -Columns @('LibraryTitle','SiteUrl','MajorVersionLimit','ItemCount'))
    </div>
  </div>
</div>

<!-- Sites Tab -->
<div id="tabSites" class="tab-panel">
  <h2>Site Inventory</h2>
  $tblSites
</div>

<!-- Libraries Tab -->
<div id="tabLibraries" class="tab-panel">
  <h2>Library Inventory</h2>
  $tblLibraries
</div>

<!-- Version Risk Tab -->
<div id="tabVersions" class="tab-panel">
  <h2>Version Storage Risk Analysis</h2>
  <p style="margin-bottom:12px;color:#555">
    Libraries flagged <span class="risk-high">High</span> have versioning enabled
    with no upper limit — storage grows unbounded. Review and set a Major Version Limit.
  </p>
  $tblVersions
</div>

<!-- Large Files Tab -->
$lfTabPanel

<!-- Governance Tab -->
<div id="tabGovernance" class="tab-panel">
  <h2>Governance &amp; Risk Indicators</h2>
  $tblGovernance
</div>

<!-- Recycle Bin Tab -->
$rbTabPanel

<footer>
  Generated by SPO-Reporting | $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') |
  Errors: $errCount | Warnings: $warnCount
</footer>

<script>$js</script>
</body>
</html>
"@

    try {
        Set-Content -Path $OutputPath -Value $html -Encoding UTF8 -Force
        Write-Log "HTML dashboard saved: $OutputPath" 'SUCCESS'
        return $OutputPath
    }
    catch {
        Write-Log "Failed to write HTML dashboard: $($_.Exception.Message)" 'ERROR'
        return $null
    }
}
