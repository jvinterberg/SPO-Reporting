function Write-Log {
    <#
    .SYNOPSIS
        Writes a formatted, colour-coded log entry to the console and optionally to a log file.
    .PARAMETER Message
        The message to log.
    .PARAMETER Level
        Severity level: INFO, WARN, ERROR, SUCCESS, DEBUG, or SECTION.
    .PARAMETER LogFilePath
        Path to the log file. Falls back to $Script:LogFilePath if not provided.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory, Position = 0)]
        [string]$Message,

        [Parameter(Position = 1)]
        [ValidateSet('INFO', 'WARN', 'ERROR', 'SUCCESS', 'DEBUG', 'SECTION')]
        [string]$Level = 'INFO',

        [string]$LogFilePath = $Script:LogFilePath
    )

    $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $padded    = $Level.PadRight(7)
    $entry     = "[$timestamp] [$padded] $Message"

    $color = switch ($Level) {
        'INFO'    { 'Cyan'    }
        'WARN'    { 'Yellow'  }
        'ERROR'   { 'Red'     }
        'SUCCESS' { 'Green'   }
        'DEBUG'   { 'Gray'    }
        'SECTION' { 'Magenta' }
        default   { 'White'   }
    }

    if ($Level -eq 'SECTION') {
        $line = '=' * 80
        Write-Host ''                -ForegroundColor $color
        Write-Host $line             -ForegroundColor $color
        Write-Host "  $Message"      -ForegroundColor $color
        Write-Host $line             -ForegroundColor $color
        if ($LogFilePath) {
            Add-Content -Path $LogFilePath -Value '' -Encoding UTF8
            Add-Content -Path $LogFilePath -Value $line -Encoding UTF8
            Add-Content -Path $LogFilePath -Value "  [$timestamp] $Message" -Encoding UTF8
            Add-Content -Path $LogFilePath -Value $line -Encoding UTF8
        }
    }
    else {
        Write-Host $entry -ForegroundColor $color
        if ($LogFilePath) {
            Add-Content -Path $LogFilePath -Value $entry -Encoding UTF8
        }
    }
}
