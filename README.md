# SPO-Reporting — SharePoint Online Governance & Storage Report

A production-ready PowerShell reporting tool that inventories SharePoint Online
and exports governance and capacity reports for IT administrators.

---

## Prerequisites

| Requirement | Details |
|---|---|
| PowerShell | 7.2 or later (required for parallel processing) |
| PnP.PowerShell | Latest stable (`Install-Module PnP.PowerShell -Scope CurrentUser`) |
| Azure App Registration | With the permissions listed below |
| PFX certificate | Uploaded to the App Registration in Entra ID |

### Required API Permissions (App Registration)

| API | Permission | Type | Why |
|---|---|---|---|
| SharePoint | `Sites.FullControl.All` | Application | Read all sites, libraries, items, admins |
| Microsoft Graph | `Sites.Read.All` | Application | Site metadata |
| Microsoft Graph | `Group.Read.All` | Application | Optional — Teams/Group detection |

> **Note:** `Group.Read.All` is not used in the current release but is reserved
> for a future enhancement that detects Teams-connected sites via Graph.

---

## Folder Structure

```
SPO-Reporting/
├── Start-SPOReport.ps1       ← Main entry point — run this
├── README.md
└── Functions/
    ├── Write-Log.ps1             Logging (console + file)
    ├── Connect-SPOReporting.ps1  Auth wrapper with retry
    ├── Get-SiteInventory.ps1     Phase 1: tenant site list
    ├── Get-LibraryInventory.ps1  Per-site: document libraries
    ├── Get-VersionAnalysis.ps1   Per-site: version risk assessment
    ├── Get-LargeFiles.ps1        Per-site: files above threshold (optional)
    ├── Get-RecycleBinData.ps1    Per-site: recycle bin stats (optional)
    ├── Get-GovernanceAnalysis.ps1 Post-processing: risk flags
    ├── Export-ReportData.ps1     CSV/JSON export helpers
    └── New-HTMLDashboard.ps1     HTML dashboard generator
```

---

## Output Files (date-stamped)

| File | Contents |
|---|---|
| `SPSites_YYYY-MM-DD.csv` | Full enriched site inventory |
| `SPLibraries_YYYY-MM-DD.csv` | Document library settings per site |
| `SPVersionRisk_YYYY-MM-DD.csv` | Versioning risk analysis |
| `SPStorageReport_YYYY-MM-DD.csv` | Storage summary (written streaming) |
| `SPGovernance_YYYY-MM-DD.csv` | Governance flags and risk levels |
| `SPLargeFiles_YYYY-MM-DD.csv` | Files above the size threshold (if enabled) |
| `SPRecycleBin_YYYY-MM-DD.csv` | Recycle bin stats per site (if enabled) |
| `SPComparison_YYYY-MM-DD.csv` | Growth/decline vs previous run (if -CompareTo) |
| `SPODashboard_YYYY-MM-DD.html` | Self-contained HTML dashboard |
| `SPOReport_YYYYMMDD_HHmmss.log` | Full run log |

---

## Authentication Setup

### Option A — App Registration with PFX Certificate (recommended)

1. In **Entra ID**, create an App Registration.
2. Under **API Permissions**, grant the permissions in the table above.
   Click **Grant admin consent**.
3. Under **Certificates & secrets**, upload the **public** certificate (`.cer`).
4. Note the **Application (client) ID** and **Directory (tenant) ID**.
5. Use the **private** PFX file as `-CertificatePath`.

```powershell
# No password needed if the PFX has none (matches the standard PnP.PowerShell setup)
.\Start-SPOReport.ps1 `
    -TenantAdminUrl  "https://contoso-admin.sharepoint.com" `
    -TenantName      "contoso" `
    -Tenant          "contoso.onmicrosoft.com" `
    -ClientId        "yyyyyyyy-yyyy-yyyy-yyyy-yyyyyyyyyyyy" `
    -CertificatePath "C:\Users\User\OneDrive\Documents\MyScripts\Sharepoint\PnP.PowerShell.pfx"

# If your PFX has a password, add -CertificatePassword:
# $pwd = Read-Host "PFX Password" -AsSecureString
# ... -CertificatePassword $pwd
```

### Option B — Interactive Login (development/testing only)

```powershell
.\Start-SPOReport.ps1 `
    -TenantAdminUrl "https://contoso-admin.sharepoint.com" `
    -TenantName     "contoso" `
    -Interactive `
    -MaxSites       10
```

---

## Example Commands

### Standard daily run — top 1000 sites
```powershell
.\Start-SPOReport.ps1 `
    -TenantAdminUrl  "https://contoso-admin.sharepoint.com" `
    -TenantName      "contoso" `
    -Tenant          "contoso.onmicrosoft.com" `
    -ClientId        "yyyyyyyy-yyyy-yyyy-yyyy-yyyyyyyyyyyy" `
    -CertificatePath "C:\Users\User\OneDrive\Documents\MyScripts\Sharepoint\PnP.PowerShell.pfx" `
    -OutputFolder    "C:\Reports\SPO" `
    -TopN            1000
```

### Full scan with recycle bin and large file detection (files > 50 MB)
```powershell
.\Start-SPOReport.ps1 `
    -TenantAdminUrl  "https://contoso-admin.sharepoint.com" `
    -TenantName      "contoso" `
    -Tenant          "contoso.onmicrosoft.com" `
    -ClientId        "yyyyyyyy-yyyy-yyyy-yyyy-yyyyyyyyyyyy" `
    -CertificatePath "C:\Users\User\OneDrive\Documents\MyScripts\Sharepoint\PnP.PowerShell.pfx" `
    -IncludeRecycleBin `
    -IncludeDetailedFileScan `
    -LargeFileSizeMB 50 `
    -ExportJson
```

### Daily comparison — highlight storage growth since yesterday
```powershell
.\Start-SPOReport.ps1 ... `
    -CompareTo "C:\Reports\SPO\SPStorageReport_2025-06-09.csv"
```

### Scoped run — finance sites only, limited threads
```powershell
.\Start-SPOReport.ps1 ... `
    -SiteFilter    "*finance*" `
    -ThrottleLimit 5
```

### Quick test run — 20 sites, interactive auth
```powershell
.\Start-SPOReport.ps1 `
    -TenantAdminUrl "https://contoso-admin.sharepoint.com" `
    -TenantName     "contoso" `
    -Interactive `
    -MaxSites       20 `
    -OutputFolder   "C:\Temp\SPOTest"
```

---

## Parameter Reference

| Parameter | Type | Default | Description |
|---|---|---|---|
| `TenantAdminUrl` | string | *required* | Admin centre URL |
| `TenantName` | string | *required* | Short name for headers/filenames |
| `Tenant` | string | *required (app auth)* | `contoso.onmicrosoft.com` or tenant GUID |
| `ClientId` | string | *required (app auth)* | App registration GUID |
| `CertificatePath` | string | *required (app auth)* | Path to PFX file |
| `CertificatePassword` | SecureString | *optional* | PFX password — omit if PFX has none |
| `Interactive` | switch | false | Use interactive login instead |
| `OutputFolder` | string | `.\Output` | Where to save all report files |
| `LargeFileSizeMB` | int | 100 | File size threshold in MB |
| `TopN` | int | 1000 | Report on the N largest sites |
| `ThrottleLimit` | int | 10 | Parallel threads for per-site collection |
| `IncludeOneDrive` | switch | false | Include personal OneDrive sites |
| `IncludeWorkpoint` | switch | false | Include Workpoint sites |
| `IncludeDetailedFileScan` | switch | false | Scan libraries for large files |
| `IncludeRecycleBin` | switch | false | Collect recycle bin statistics |
| `ExcludeSystemLibraries` | switch | false | Skip system libraries in inventory |
| `SiteFilter` | string | (none) | Wildcard URL filter e.g. `*finance*` |
| `MaxSites` | int | 0 (disabled) | Hard limit for testing |
| `CompareTo` | string | (none) | Path to previous CSV for comparison |
| `ExportJson` | switch | false | Also export datasets as JSON |

---

## Daily Comparison Workflow

The tool is designed for daily scheduled runs. To track growth and decline:

1. Run daily with `-OutputFolder` pointing to the same folder.
2. Files are date-stamped so previous runs are preserved.
3. Pass yesterday's storage CSV to `-CompareTo` to generate a delta report:

```powershell
$yesterday = "C:\Reports\SPO\SPStorageReport_$((Get-Date).AddDays(-1).ToString('yyyy-MM-dd')).csv"
.\Start-SPOReport.ps1 ... -CompareTo $yesterday
```

---

## Performance Notes

- **Phase 1** (site enumeration) fetches all sites from the admin centre in a
  single call. For 30,000+ sites this takes 5–15 minutes.
- **Phase 2** (per-site detail) runs in parallel. Default `ThrottleLimit` is 10.
  Increase to 20 for faster runs on tenants with reliable throttling handling,
  or reduce if you see many 429/503 errors.
- **`-IncludeDetailedFileScan`** scans every document library item with a CAML
  query. Add 2–10 minutes per 1,000 sites depending on library size.
- **`-IncludeRecycleBin`** adds a recycle bin API call per site.
- CSV files are written **as each site is processed** (streaming), so you have
  partial results available immediately and the run is resumable in a future
  version.

---

## Governance Risk Levels

| Level | Meaning |
|---|---|
| **High** | Immediate attention recommended |
| **Medium** | Review and assess |
| **Low** | No significant issues detected |

**High-risk flags:**
- External sharing set to "Anyone" (anonymous links)
- No site owners or admins detected
- Libraries with unlimited versioning and no version cap

**Medium-risk flags:**
- External sharing enabled (authenticated external users)
- Single owner/admin (single point of failure)
- Site has not had content changes in 90+ days
- Large site (>100 GB) with no storage quota

---

## Extending the Solution

- Add new columns: update the `[PSCustomObject]@{...}` in the relevant function
  and add the column name to the `$Columns` array in `New-HTMLDashboard.ps1`.
- Add a new dataset: create a new function in `Functions/`, dot-source it in
  `Start-SPOReport.ps1`, call it in the parallel block, and add a new tab in
  `New-HTMLDashboard.ps1`.
- All functions are independent and can be called stand-alone after connecting
  via `Connect-PnPOnline`.
