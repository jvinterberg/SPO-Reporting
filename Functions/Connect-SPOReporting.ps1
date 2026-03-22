function Connect-SPOReporting {
    <#
    .SYNOPSIS
        Connects to a SharePoint Online site or admin centre using either interactive
        login or app-based certificate authentication.
    .PARAMETER Url
        The full URL of the SharePoint site or admin centre to connect to.
    .PARAMETER Tenant
        Tenant identifier — accepts either the .onmicrosoft.com domain
        (e.g. 'contoso.onmicrosoft.com') or the Azure AD Tenant GUID.
        Required for app-based auth.
    .PARAMETER ClientId
        App Registration Client ID (required for app-based auth).
    .PARAMETER CertificatePath
        Path to the PFX certificate file (required for app-based auth).
    .PARAMETER CertificatePassword
        PFX certificate password as a SecureString. Omit if the PFX has no password.
    .PARAMETER Interactive
        Switch to force interactive browser-based authentication.
    .OUTPUTS
        [bool] - $true on success, $false on failure.
    .NOTES
        Required API permissions for app-based auth:
          - SharePoint: Sites.FullControl.All
          - Graph:      Sites.Read.All, Group.Read.All (optional, for Teams detection)
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Url,

        [string]$Tenant,
        [string]$ClientId,
        [string]$CertificatePath,
        [SecureString]$CertificatePassword,   # optional — omit if PFX has no password

        [switch]$Interactive
    )

    $maxRetries = 3
    $attempt    = 0

    while ($attempt -lt $maxRetries) {
        $attempt++
        try {
            if ($Interactive) {
                Write-Log "Connecting interactively to: $Url"
                Connect-PnPOnline -Url $Url -Interactive -ErrorAction Stop
            }
            else {
                Write-Log "Connecting via App Registration (certificate) to: $Url"
                $connectArgs = @{
                    Url             = $Url
                    ClientId        = $ClientId
                    Tenant          = $Tenant
                    CertificatePath = $CertificatePath
                    ErrorAction     = 'Stop'
                }
                # Only pass CertificatePassword if one was supplied
                if ($CertificatePassword) {
                    $connectArgs['CertificatePassword'] = $CertificatePassword
                }
                Connect-PnPOnline @connectArgs
            }
            Write-Log "Connection established: $Url" 'SUCCESS'
            return $true
        }
        catch {
            $msg = $_.Exception.Message
            if ($msg -like '*throttl*' -or $msg -like '*429*' -or $msg -like '*503*') {
                $wait = [math]::Pow(2, $attempt) * 5
                Write-Log "Throttled connecting to $Url. Waiting ${wait}s (attempt $attempt/$maxRetries)..." 'WARN'
                Start-Sleep -Seconds $wait
            }
            else {
                Write-Log "Failed to connect to $Url - $msg" 'ERROR'
                return $false
            }
        }
    }

    Write-Log "Exceeded retry limit connecting to $Url" 'ERROR'
    return $false
}
