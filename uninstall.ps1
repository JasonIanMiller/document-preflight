# Removes "Preflight Check" from the right-click > Send to menu, and deletes its
# saved reports and temporary files. This folder and your documents stay.
# How to run it: see README.md.
# Keep this file plain ASCII.
param(
    # For the tests.
    [string]$SendTo,
    [string]$DataDir,
    [switch]$Quiet
)
$ErrorActionPreference = 'Stop'
if (-not $SendTo) { $SendTo = Join-Path $env:APPDATA 'Microsoft\Windows\SendTo' }
if (-not $DataDir) { $DataDir = Join-Path $env:LOCALAPPDATA 'document-preflight' }

function Show-Result([string]$Text, [string]$Icon) {
    if ($Quiet) { Write-Output $Text; return }
    Add-Type -AssemblyName System.Windows.Forms
    [void][Windows.Forms.MessageBox]::Show($Text, 'Document Preflight', 'OK', $Icon)
}

try {
    $done = @()
    $link = Join-Path $SendTo 'Preflight Check.lnk'
    if (Test-Path -LiteralPath $link) {
        $s = (New-Object -ComObject WScript.Shell).CreateShortcut($link)
        # Only remove the shortcut that install.ps1 made.
        if ($s.Arguments -like '*\Start-Preflight.ps1"*') {
            Remove-Item -LiteralPath $link -Force
            $done += 'Removed the Send To shortcut.'
        } else { $done += "Left a different shortcut named 'Preflight Check' alone." }
    } else { $done += 'The Send To shortcut was already gone.' }

    if ((Split-Path $DataDir -Leaf) -eq 'document-preflight' -and (Test-Path -LiteralPath $DataDir)) {
        Remove-Item -LiteralPath $DataDir -Recurse -Force
        $done += 'Deleted saved reports and temporary files.'
    }
    Show-Result ($done -join "`n") 'Information'
} catch {
    Show-Result "Uninstall didn't finish. $($_.Exception.Message)" 'Error'
    exit 1
}
