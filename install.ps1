# Adds "Preflight Check" to the right-click > Send to menu.
# Safe to run again at any time. Writes one shortcut and nothing else: no registry.
# How to run it: see README.md.
# Keep this file plain ASCII.
param(
    # For the tests.
    [string]$SendTo,
    [switch]$Quiet
)
$ErrorActionPreference = 'Stop'
if (-not $SendTo) { $SendTo = Join-Path $env:APPDATA 'Microsoft\Windows\SendTo' }

function Show-Result([string]$Text, [string]$Icon) {
    if ($Quiet) { Write-Output $Text; return }
    Add-Type -AssemblyName System.Windows.Forms
    [void][Windows.Forms.MessageBox]::Show($Text, 'Document Preflight', 'OK', $Icon)
}

try {
    $tool = Join-Path $PSScriptRoot 'Start-Preflight.ps1'
    if (-not (Test-Path -LiteralPath $tool)) { throw "Start-Preflight.ps1 is missing from $PSScriptRoot." }
    $link = Join-Path $SendTo 'Preflight Check.lnk'
    $target = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $arguments = "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$tool`""

    $existed = Test-Path -LiteralPath $link
    $s = (New-Object -ComObject WScript.Shell).CreateShortcut($link)
    if ($existed -and $s.Arguments -notlike '*\Start-Preflight.ps1"*') {
        throw "A different shortcut named 'Preflight Check' is already in the Send To folder. It was left alone."
    }
    $s.TargetPath = $target
    $s.Arguments = $arguments
    $s.WindowStyle = 7      # start minimized, so less of a window shows
    $s.Description = 'Check resumes and cover letters against your preflight rules'
    $s.Save()
    Show-Result "Installed. To use it, select one or more .docx files, then right-click > Send to > Preflight Check." 'Information'
} catch {
    Show-Result "Not installed. $($_.Exception.Message)" 'Error'
    exit 1
}
